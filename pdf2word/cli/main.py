# -*- coding: utf-8 -*-
"""
命令行入口。

设计要点：
  - 预检阶段在主线程串行完成（要交互式输密码，不能放线程里）
  - 转换阶段可并发，单个文件失败绝不中断整批
  - 退出码：0 全部成功；1 有失败或跳过；2 参数/环境错误
"""

from __future__ import annotations

import argparse
import getpass
import os
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Optional, Tuple

from .. import __app_name__, __version__
from ..core.pipeline import convert
from ..infra.errors import (
    CorruptedPdfError,
    EncryptedPdfError,
    FileTooLargeError,
    NotPdfError,
    Pdf2WordError,
    TooManyPagesError,
    WrongPasswordError,
)
from ..infra.limits import MAX_FILE_BYTES, MAX_PAGES, human_size
from ..infra.naming import release, reserve_output_path, reset_reservations
from ..infra.probe import PdfInfo, probe
from ..infra.report import (
    STATUS_FAILED,
    STATUS_OK,
    STATUS_SKIPPED,
    BatchReport,
    TaskResult,
    status_for_error,
)

EXIT_OK = 0
EXIT_PARTIAL = 1
EXIT_USAGE = 2

MAX_PASSWORD_TRIES = 3


# ---------------------------------------------------------------- 终端输出

class Printer:
    """
    极简终端输出，带可选颜色。

    安静模式（-q）只压掉过程信息；错误行与最终汇总始终输出。
    """

    def __init__(self, quiet: bool = False, stream=None):
        self.quiet = quiet
        self.stream = stream or sys.stdout
        self.color = self._detect_color()
        self._lock = threading.Lock()

    @staticmethod
    def _detect_color() -> bool:
        if os.environ.get("NO_COLOR"):
            return False
        try:
            if not sys.stdout.isatty():
                return False
        except Exception:
            return False
        if os.name == "nt":
            # Windows 10+ 需要显式打开 VT 处理
            try:
                import ctypes

                kernel32 = ctypes.windll.kernel32
                kernel32.SetConsoleMode(kernel32.GetStdHandle(-11), 7)
            except Exception:
                return False
        return True

    def _wrap(self, text: str, code: str) -> str:
        return f"\033[{code}m{text}\033[0m" if self.color else text

    def red(self, t: str) -> str:
        return self._wrap(t, "31")

    def green(self, t: str) -> str:
        return self._wrap(t, "32")

    def yellow(self, t: str) -> str:
        return self._wrap(t, "33")

    def dim(self, t: str) -> str:
        return self._wrap(t, "2")

    def info(self, text: str = "") -> None:
        """过程信息，安静模式下不输出。"""
        if self.quiet:
            return
        self.out(text)

    def out(self, text: str = "") -> None:
        """必须让用户看到的输出（错误、汇总），安静模式下也输出。"""
        with self._lock:
            print(text, file=self.stream, flush=True)


# ---------------------------------------------------------------- 输入收集

def collect_inputs(inputs: List[str], recursive: bool) -> Tuple[List[str], List[str]]:
    """
    把用户给的路径展开成 PDF 文件列表。

    返回 (文件列表, 找不到的路径列表)。文件列表保持去重后的稳定顺序。
    """
    files: List[str] = []
    missing: List[str] = []
    seen = set()

    def push(path: str) -> None:
        abs_path = os.path.abspath(path)
        key = os.path.normcase(abs_path)
        if key not in seen:
            seen.add(key)
            files.append(abs_path)

    for raw in inputs:
        path = os.path.expanduser(raw)
        if os.path.isdir(path):
            if recursive:
                walker = os.walk(path)
            else:
                walker = [(path, [], os.listdir(path))]
            for root, _dirs, names in walker:
                for name in sorted(names):
                    if name.lower().endswith(".pdf") and not name.startswith("~$"):
                        push(os.path.join(root, name))
        elif os.path.isfile(path):
            # 显式指定的文件不挑扩展名，交给预检判断
            push(path)
        else:
            missing.append(raw)

    return files, missing


# ---------------------------------------------------------------- 密码解析

class PasswordResolver:
    """
    为加密 PDF 找到能打开的密码。

    顺序：无密码直接打开 -> 已知的密码（--password 与之前成功过的）-> 交互式输入。
    成功过的密码会被记住，同一批里多个加密文件不用反复输入。
    """

    def __init__(self, given: Optional[str], interactive: bool, printer: Printer):
        self.known: List[str] = []
        if given:
            self.known.append(given)
        self.interactive = interactive
        self.printer = printer

    def remember(self, password: str) -> None:
        if password and password not in self.known:
            self.known.append(password)

    def _prompt(self, path: str, attempt: int) -> Optional[str]:
        name = os.path.basename(path)
        try:
            pw = getpass.getpass(f"请输入「{name}」的打开密码（回车放弃）: ")
        except (EOFError, KeyboardInterrupt):
            return None
        return pw or None

    def resolve(self, path: str) -> Tuple[Optional[str], PdfInfo]:
        """返回 (密码或 None, 预检信息)。找不到可用密码时抛 EncryptedPdfError。"""
        try:
            return None, probe(path)
        except EncryptedPdfError as first_err:
            last_err: Pdf2WordError = first_err

        for pw in list(self.known):
            try:
                info = probe(path, password=pw)
                return pw, info
            except (WrongPasswordError, EncryptedPdfError) as exc:
                last_err = exc

        if self.interactive:
            for attempt in range(MAX_PASSWORD_TRIES):
                pw = self._prompt(path, attempt)
                if pw is None:
                    break
                try:
                    info = probe(path, password=pw)
                    self.remember(pw)
                    return pw, info
                except (WrongPasswordError, EncryptedPdfError) as exc:
                    last_err = exc
                    self.printer.out(self.red("  密码不正确，请重试。"))

        raise last_err


# ---------------------------------------------------------------- 单文件处理

def classify_error(exc: Pdf2WordError) -> str:
    """把错误映射成任务状态。逻辑在 infra.report.status_for_error，界面层共用。"""
    return status_for_error(exc)


def run_one(
    source: str,
    password: Optional[str],
    out_dir: Optional[str],
    max_pages: Optional[int],
    mode: str = "layout",
) -> TaskResult:
    """转换一个已通过预检的文件。异常一律转成 TaskResult，不外抛。"""
    reserved = None
    try:
        reserved = reserve_output_path(source, out_dir)
        stats = convert(
            source,
            reserved,
            password=password,
            max_pages=max_pages,
            skip_probe=True,  # 预检阶段已做过
            mode=mode,
        )
        return TaskResult(
            source=source,
            status=STATUS_OK,
            output=stats.get("output"),
            message="转换完成",
            stats=stats,
            hints=stats.get("hints", {}),
        )
    except Pdf2WordError as exc:
        if reserved:
            release(reserved)
        return TaskResult(
            source=source,
            status=classify_error(exc),
            error_code=exc.code,
            message=exc.message,
            detail=exc.detail or "",
        )
    except Exception as exc:  # 兜底：任何意外都不许中断整批
        if reserved:
            release(reserved)
        return TaskResult(
            source=source,
            status=STATUS_FAILED,
            error_code="internal",
            message=f"转换时发生未预期的错误：{type(exc).__name__}",
            detail=str(exc),
        )


# ---------------------------------------------------------------- 报告输出

def print_result(printer: Printer, result: TaskResult) -> None:
    name = result.name
    if result.status == STATUS_OK:
        st = result.stats
        bits = [f"{st.get('pages', 0)} 页", f"{st.get('paragraphs', 0)} 段"]
        if st.get("tables"):
            bits.append(f"{st['tables']} 表格")
        if st.get("ocr_avg") is not None:
            bits.append(f"OCR {st['ocr_avg']:.2f}")
        bits.append(f"{st.get('seconds', 0)}s")
        printer.info(f"  {printer.green('成功')}  {name}  " + printer.dim(" · ".join(bits)))
        for msg in result.hints.get("messages", []):
            printer.info(f"        {printer.yellow('提示')} {msg}")
    elif result.status == STATUS_SKIPPED:
        printer.out(f"  {printer.red('跳过')}  {name}  {result.message}")
    else:
        printer.out(f"  {printer.red('失败')}  {name}  {result.message}")


def print_summary(printer: Printer, report: BatchReport) -> None:
    printer.out()
    printer.out("=" * 60)
    printer.out(
        f"共 {report.total} 个文件："
        f"{printer.green(str(report.ok_count) + ' 成功')}，"
        f"{printer.yellow(str(report.skipped_count) + ' 跳过')}，"
        f"{printer.red(str(report.failed_count) + ' 失败')}，"
        f"耗时 {report.seconds:.1f}s"
    )
    if report.attention_count:
        printer.out(
            printer.yellow(f"其中 {report.attention_count} 个文件识别结果需要人工校对。")
        )

    skipped = report.by_status(STATUS_SKIPPED)
    if skipped:
        printer.out()
        printer.out("跳过的文件：")
        for r in skipped:
            printer.out(f"  - {r.name}：{r.message}")

    failed = report.by_status(STATUS_FAILED)
    if failed:
        printer.out()
        printer.out("失败的文件：")
        for r in failed:
            printer.out(f"  - {r.name}：{r.message}")
            if r.detail:
                printer.out(printer.dim(f"      {r.detail}"))


# ---------------------------------------------------------------- 参数与主流程

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="pdf2word",
        description=f"{__app_name__} —— 把 PDF 转成可编辑 Word，全程本地离线，不联网。",
    )
    p.add_argument("inputs", nargs="+", help="PDF 文件或文件夹，可混合指定多个")
    p.add_argument("-o", "--output", metavar="目录", help="输出目录，默认与源文件同目录")
    p.add_argument("-r", "--recursive", action="store_true", help="文件夹递归查找 PDF")
    p.add_argument("--password", metavar="密码", help="加密 PDF 的打开密码")
    p.add_argument(
        "--no-prompt",
        action="store_true",
        help="遇到加密文件时不交互询问密码，直接记为失败",
    )
    p.add_argument("-j", "--jobs", type=int, default=1, metavar="N", help="并发转换文件数，默认 1")
    p.add_argument("--max-pages", type=int, default=None, metavar="N", help="只转换前 N 页（调试用）")
    p.add_argument(
        "--mode",
        choices=("layout", "text"),
        default="layout",
        help="转换模式：layout=高保真（还原表格与版面，默认）；text=仅提取文字（不找表，按阅读序出段落）",
    )
    p.add_argument("--report", metavar="文件.json", help="把详细结果导出为 JSON")
    p.add_argument("-q", "--quiet", action="store_true", help="只输出错误与最终汇总")
    p.add_argument("--version", action="version", version=f"pdf2word {__version__}")
    return p


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.jobs < 1:
        parser.error("--jobs 至少为 1")

    printer = Printer(quiet=args.quiet)

    files, missing = collect_inputs(args.inputs, args.recursive)
    for path in missing:
        printer.out(printer.red(f"找不到路径：{path}"))
    if not files:
        printer.out(printer.red("没有找到任何 PDF 文件。"))
        return EXIT_USAGE

    interactive = not args.no_prompt and sys.stdin is not None and sys.stdin.isatty()
    resolver = PasswordResolver(args.password, interactive, printer)

    reset_reservations()
    report = BatchReport()
    t0 = time.time()

    printer.info(f"共找到 {len(files)} 个 PDF，开始预检…")

    # ---- 阶段一：主线程串行预检（需要交互输密码）
    ready: List[Tuple[str, Optional[str]]] = []
    for source in files:
        try:
            password, info = resolver.resolve(source)
        except Pdf2WordError as exc:
            result = TaskResult(
                source=source,
                status=classify_error(exc),
                error_code=exc.code,
                message=exc.message,
                detail=exc.detail or "",
            )
            report.add(result)
            print_result(printer, result)
            continue
        except Exception as exc:
            result = TaskResult(
                source=source,
                status=STATUS_FAILED,
                error_code="internal",
                message=f"预检时发生未预期的错误：{type(exc).__name__}",
                detail=str(exc),
            )
            report.add(result)
            print_result(printer, result)
            continue

        if not args.quiet:
            note = f"{info.pages} 页 · {human_size(info.size_bytes)}"
            if info.encrypted:
                note += " · 已加密"
            printer.info(printer.dim(f"  预检通过  {info.name}  {note}"))
        ready.append((source, password))

    # ---- 阶段二：转换（可并发）
    if ready:
        printer.info(f"\n开始转换 {len(ready)} 个文件…")
        if args.jobs == 1:
            for source, password in ready:
                result = run_one(source, password, args.output, args.max_pages, args.mode)
                report.add(result)
                print_result(printer, result)
        else:
            with ThreadPoolExecutor(max_workers=args.jobs) as pool:
                futures = {
                    pool.submit(run_one, source, password, args.output, args.max_pages, args.mode): source
                    for source, password in ready
                }
                for fut in as_completed(futures):
                    result = fut.result()
                    report.add(result)
                    print_result(printer, result)

    report.seconds = time.time() - t0
    print_summary(printer, report)

    if args.report:
        report.to_json(args.report)
        printer.out(f"\n详细报告已写入：{os.path.abspath(args.report)}")

    if report.failed_count or report.skipped_count:
        return EXIT_PARTIAL
    return EXIT_OK


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
