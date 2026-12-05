# -*- coding: utf-8 -*-
"""
界面工作线程：批量转换在后台线程跑，界面线程只收信号。

复用 pipeline.convert 的两个回调实现"真"暂停与"真"取消：
  on_progress   —— 每翻一页都会调用。暂停时在这里阻塞工作线程，
                   界面线程不受影响，所以能真正停在某一页中间。
  should_cancel —— 每页开始前检查。置位后 convert 抛 CancelledError，
                   当前文件被干净地放弃，已完成的页不会留下半个文件。

密码输入必须回到界面线程（弹窗要事件循环），所以工作线程发信号后阻塞等答案。
"""

from __future__ import annotations

import queue
import threading
import time
from typing import List, Optional

from PySide6.QtCore import QObject, Signal, Slot

from ..core.pipeline import convert
from ..infra.errors import (
    CancelledError,
    EncryptedPdfError,
    Pdf2WordError,
    WrongPasswordError,
)
from ..infra.naming import release, reserve_output_path, reset_reservations
from ..infra.probe import PdfInfo, probe
from ..infra.report import (
    STATUS_CANCELLED,
    STATUS_FAILED,
    STATUS_OK,
    BatchReport,
    TaskResult,
)

MAX_PASSWORD_TRIES = 3


class ConversionWorker(QObject):
    """跑一批转换任务。"""

    taskStarted = Signal(int)
    taskProgress = Signal(int, int, int)  # 行号, 当前页, 总页数
    taskFinished = Signal(int, object)  # 行号, TaskResult
    needPassword = Signal(int, str, int)  # 行号, 路径, 第几次尝试
    passwordLearned = Signal(str)  # 某个密码验证成功，界面层记住供后续批次复用
    batchFinished = Signal(object)  # BatchReport
    logMessage = Signal(str)

    def __init__(
        self,
        rows: List[int],
        paths: List[str],
        out_dir: Optional[str] = None,
        max_pages: Optional[int] = None,
        passwords: Optional[List[str]] = None,
        parent=None,
        convert_func=None,
        out_ext: str = ".docx",
        convert_kwargs: Optional[dict] = None,
        verb: str = "转换",
    ):
        super().__init__(parent)
        self.rows = rows
        self.paths = paths
        self.out_dir = out_dir
        self.max_pages = max_pages
        # 三个功能（转 Word / 转 Excel）共用这一套线程、暂停、密码、失败隔离逻辑，
        # 差别只由"调哪个转换函数、写什么扩展名、多带哪些参数"表达。
        # 这样每加一个功能不用再抄一遍线程代码 —— 抄出来的副本迟早各自跑偏。
        self._convert = convert_func or convert
        self.out_ext = out_ext
        self._convert_kwargs = dict(convert_kwargs or {})
        self.verb = verb

        self._cancel = threading.Event()
        self._resume = threading.Event()
        self._resume.set()  # 置位 = 允许继续
        self._answer: "queue.Queue[Optional[str]]" = queue.Queue()
        self._known_passwords: List[str] = list(passwords or [])

    # ---- 界面线程调用的控制方法

    def pause(self) -> None:
        """暂停：当前页处理完后停在原地。"""
        self._resume.clear()

    def resume(self) -> None:
        self._resume.set()

    @property
    def paused(self) -> bool:
        return not self._resume.is_set()

    def cancel(self) -> None:
        """取消：放弃当前文件并停止后续任务。"""
        self._cancel.set()
        self._resume.set()  # 必须放行，否则会一直卡在暂停的等待里
        # 也必须放行密码等待：工作线程可能正阻塞在 _answer.get()，
        # 只置位 _cancel 叫不醒它，线程会永久卡死（实测过）。
        # 多放一个 None 无害——后续 _resolve_password 会先检查 _cancel。
        self._answer.put(None)

    def provide_password(self, password: Optional[str]) -> None:
        """界面线程把用户输入的密码交回来；None 表示放弃。"""
        self._answer.put(password)

    def abort_password_prompt(self) -> None:
        """窗口关闭等场景下解开密码等待，避免工作线程永久阻塞。"""
        self._answer.put(None)

    # ---- 工作线程内部

    def _wait_if_paused(self) -> None:
        """在 on_progress 里调用：暂停期间阻塞工作线程。"""
        while not self._resume.wait(timeout=0.2):
            if self._cancel.is_set():
                return

    def _should_cancel(self) -> bool:
        return self._cancel.is_set()

    def _resolve_password(self, row: int, path: str) -> tuple:
        """返回 (密码或 None, PdfInfo)。找不到可用密码时抛 Pdf2WordError。"""
        try:
            return None, probe(path)
        except EncryptedPdfError as first_err:
            last_err: Pdf2WordError = first_err

        for pw in list(self._known_passwords):
            try:
                return pw, probe(path, password=pw)
            except (WrongPasswordError, EncryptedPdfError) as exc:
                last_err = exc

        for attempt in range(MAX_PASSWORD_TRIES):
            if self._cancel.is_set():
                raise CancelledError(f"{self.verb}已取消。")
            self.needPassword.emit(row, path, attempt)
            pw = self._answer.get()  # 阻塞等界面线程的答案
            # 被 cancel() 放行时拿到的是 None，必须先判取消，
            # 否则会走到下面的 raise last_err，把"已取消"误报成"密码错误"。
            if self._cancel.is_set():
                raise CancelledError(f"{self.verb}已取消。")
            if pw is None:
                break
            try:
                info = probe(path, password=pw)
                if pw not in self._known_passwords:
                    self._known_passwords.append(pw)
                    self.passwordLearned.emit(pw)
                return pw, info
            except (WrongPasswordError, EncryptedPdfError) as exc:
                last_err = exc

        raise last_err

    def _run_one(self, row: int, path: str) -> TaskResult:
        # 1) 预检 + 密码
        try:
            password, _info = self._resolve_password(row, path)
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
            return TaskResult(source=path, status=STATUS_CANCELLED, message=f"{self.verb}已取消。")

        # 2) 占位输出路径
        # 必须自己接住异常：reserve_output_path 内部会 os.makedirs，
        # 输出目录无写权限 / 被同名文件占用 / 磁盘满 / 路径超长都会抛 OSError。
        # 这里若不接住，异常会击穿 run()，batchFinished 永不发出，
        # 界面永久停在"正在转换 N/M"且按钮全灰，只能强杀进程。
        try:
            reserved = reserve_output_path(path, self.out_dir, ext=self.out_ext)
        except OSError as exc:
            return TaskResult(
                source=path,
                status=STATUS_FAILED,
                error_code="output_unavailable",
                message="无法在输出目录创建文件，请检查该目录是否存在、是否有写入权限、磁盘是否已满。",
                detail=f"{type(exc).__name__}: {exc}",
            )
        except Exception as exc:
            return TaskResult(
                source=path,
                status=STATUS_FAILED,
                error_code="internal",
                message=f"准备输出路径时发生未预期的错误：{type(exc).__name__}",
                detail=str(exc),
            )

        def on_progress(cur: int, total: int, _stage: str) -> None:
            self.taskProgress.emit(row, cur, total)
            self._wait_if_paused()

        # 3) 转换
        try:
            stats = self._convert(
                path,
                reserved,
                password=password,
                max_pages=self.max_pages,
                on_progress=on_progress,
                should_cancel=self._should_cancel,
                skip_probe=True,  # 上面已预检过
                **self._convert_kwargs,
            )
            return TaskResult(
                source=path,
                status=STATUS_OK,
                output=stats.get("output"),
                message=f"{self.verb}完成",
                stats=stats,
                hints=stats.get("hints", {}),
            )
        except CancelledError as exc:
            release(reserved)
            return TaskResult(source=path, status=STATUS_CANCELLED, message=exc.message)
        except Pdf2WordError as exc:
            release(reserved)
            return TaskResult(
                source=path,
                status=self._status_for(exc),
                error_code=exc.code,
                message=exc.message,
                detail=exc.detail or "",
            )
        except Exception as exc:
            release(reserved)
            return TaskResult(
                source=path,
                status=STATUS_FAILED,
                error_code="internal",
                message=f"{self.verb}时发生未预期的错误：{type(exc).__name__}",
                detail=str(exc),
            )

    @staticmethod
    def _status_for(exc: Pdf2WordError) -> str:
        from ..infra.report import status_for_error

        return status_for_error(exc)

    @Slot()
    def run(self) -> None:
        """在工作线程里跑完整批。单个文件失败绝不中断整批。"""
        report = BatchReport()
        t0 = time.time()
        reset_reservations()

        for row, path in zip(self.rows, self.paths):
            if self._cancel.is_set():
                report.add(
                    TaskResult(source=path, status=STATUS_CANCELLED, message="已取消，未转换。")
                )
                self.taskFinished.emit(row, report.results[-1])
                continue

            self.taskStarted.emit(row)
            # 兜底：_run_one 内部已把可预期错误都转成 TaskResult，
            # 这里再防一层，保证任何意外都不会让 batchFinished 缺席——
            # 一旦缺席，界面会永久卡在"正在转换"，用户只能强杀进程。
            try:
                result = self._run_one(row, path)
            except Exception as exc:
                result = TaskResult(
                    source=path,
                    status=STATUS_FAILED,
                    error_code="internal",
                    message=f"{self.verb}时发生未预期的错误：{type(exc).__name__}",
                    detail=str(exc),
                )
            report.add(result)
            self.taskFinished.emit(row, result)

        report.seconds = time.time() - t0
        self.batchFinished.emit(report)
