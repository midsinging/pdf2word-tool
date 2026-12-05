# -*- coding: utf-8 -*-
"""
「PDF 转 Excel」命令行入口。

与 `pdf2word`（转 Word）刻意共用同一套骨架：预检、密码、并发、报告、
"绝不覆盖"规则都直接复用 cli.main 里的现成件，避免两套口径各自漂移。
差别只有三处：
  - 输出扩展名 .xlsx
  - 走 core.xlspipeline.convert
  - 多一个 --no-merge（不合并跨页续表）

退出码沿用全局约定：0 全部成功；1 有失败或跳过；2 参数/环境错误。
"""

from __future__ import annotations

import argparse
import os
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Optional, Tuple

from .. import __app_name__, __version__
from ..core.xlspipeline import convert as convert_xlsx
from ..infra.errors import Pdf2WordError
from ..infra.limits import MAX_FILE_BYTES, MAX_PAGES, human_size
from ..infra.naming import release, reserve_output_path, reset_reservations
from ..infra.probe import probe
from ..infra.report import (
    STATUS_FAILED,
    STATUS_OK,
    STATUS_SKIPPED,
    BatchReport,
    TaskResult,
)
from .main import (
    EXIT_OK,
    EXIT_PARTIAL,
    EXIT_USAGE,
    PasswordResolver,
    Printer,
    classify_error,
    collect_inputs,
)

OUT_EXT = ".xlsx"


def run_one(
    source: str,
    password: Optional[str],
    out_dir: Optional[str],
    max_pages: Optional[int],
    merge: bool = True,
) -> TaskResult:
    """导出一个已通过预检的文件。异常一律转成 TaskResult，不外抛。"""
    reserved = None
    try:
        reserved = reserve_output_path(source, out_dir, ext=OUT_EXT)
        stats = convert_xlsx(
            source,
            reserved,
            password=password,
            max_pages=max_pages,
            skip_probe=True,  # 预检阶段已做过
            merge=merge,
        )
        return TaskResult(
            source=source,
            status=STATUS_OK,
            output=stats.get("output"),
            message=f"导出 {stats.get('tables', 0)} 张表",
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
            message=f"导出时发生未预期的错误：{type(exc).__name__}",
            detail=str(exc),
        )


def print_result(printer: Printer, result: TaskResult) -> None:
    name = result.name
    if result.status == STATUS_OK:
        st = result.stats
        bits = [
            f"{st.get('pages', 0)} 页",
            f"{st.get('tables', 0)} 张表",
            f"{st.get('data_rows', 0)} 行",
        ]
        if st.get("merged_tables"):
            bits.append(f"合并 {st['merged_tables']} 处续表")
        bits.append(f"{st.get('seconds', 0)}s")
        printer.info(f"  {printer.green('成功')}  {name}  " + printer.dim(" · ".join(bits)))
        for msg in result.hints.get("messages", []):
            printer.info(f"        {printer.yellow('提示')} {msg}")
    elif result.status == STATUS_SKIPPED:
        printer.out(f"  {printer.yellow('跳过')}  {name}  {result.message}")
    else:
        printer.out(f"  {printer.red('失败')}  {name}  {result.message}")


def print_summary(printer: Printer, report: BatchReport) -> None:
    total_tables = sum(
        r.stats.get("tables", 0) for r in report.by_status(STATUS_OK)
    )
    total_rows = sum(
        r.stats.get("data_rows", 0) for r in report.by_status(STATUS_OK)
    )
    printer.out()
    printer.out("=" * 60)
    printer.out(
        f"共 {report.total} 个文件："
        f"{printer.green(str(report.ok_count) + ' 成功')}，"
        f"{printer.yellow(str(report.skipped_count) + ' 跳过')}，"
        f"{printer.red(str(report.failed_count) + ' 失败')}，"
        f"导出 {total_tables} 张表 / {total_rows} 行，耗时 {report.seconds:.1f}s"
    )
    if report.attention_count:
        printer.out(
            printer.yellow(f"其中 {report.attention_count} 个文件识别结果需要人工校对。")
        )

    for status, label in ((STATUS_SKIPPED, "跳过的文件"), (STATUS_FAILED, "失败的文件")):
        items = report.by_status(status)
        if not items:
            continue
        printer.out()
        printer.out(f"{label}：")
        for r in items:
            printer.out(f"  - {r.name}：{r.message}")
            if r.detail:
                printer.out(printer.dim(f"      {r.detail}"))


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="pdf2word-xlsx",
        description=f"{__app_name__} —— 把 PDF 里的表格导出成 Excel，全程本地离线，不联网。",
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
    p.add_argument(
        "--no-merge",
        action="store_true",
        help="不合并跨页续表（默认会把相邻页、表头相同的续表并成一个工作表）",
    )
    p.add_argument("-j", "--jobs", type=int, default=1, metavar="N", help="并发处理文件数，默认 1")
    p.add_argument("--max-pages", type=int, default=None, metavar="N", help="只处理前 N 页（调试用）")
    p.add_argument("--report", metavar="文件.json", help="把详细结果导出为 JSON")
    p.add_argument("-q", "--quiet", action="store_true", help="只输出错误与最终汇总")
    p.add_argument("--version", action="version", version=f"pdf2word-xlsx {__version__}")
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

    # ---- 阶段一：主线程串行预检（要交互输密码）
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

    # ---- 阶段二：导出（可并发）
    if ready:
        printer.info(f"\n开始导出 {len(ready)} 个文件…")
        merge = not args.no_merge
        if args.jobs == 1:
            for source, password in ready:
                result = run_one(source, password, args.output, args.max_pages, merge)
                report.add(result)
                print_result(printer, result)
        else:
            with ThreadPoolExecutor(max_workers=args.jobs) as pool:
                futures = {
                    pool.submit(
                        run_one, source, password, args.output, args.max_pages, merge
                    ): source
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
