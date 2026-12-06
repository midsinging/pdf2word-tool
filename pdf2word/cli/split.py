# -*- coding: utf-8 -*-
"""
命令行拆分入口。

与转换入口共用同一套基础设施：输入展开、密码解析、结果汇总、退出码语义。
差别只在"一个文件产出多份"：所以状态仍按**源文件**记一条，
拆出的份数、每份的文件名放在 stats 里。

退出码：0 全部成功；1 有失败或跳过；2 参数/环境错误。
两种用法等价：
    pdf2word-split 报告.pdf --pages 1-3,5
    python -m pdf2word split 报告.pdf --pages 1-3,5
"""

from __future__ import annotations

import argparse
import os
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import List, Optional

from .. import __version__
from ..core.pagespec import MODE_EVERY, MODE_PARTS, MODE_RANGES, build_plan
from ..core.splitter import split_pdf
from ..infra.errors import Pdf2WordError
from ..infra.naming import reset_reservations
from ..infra.report import BatchReport, TaskResult, status_for_error
from .main import (
    EXIT_OK,
    EXIT_PARTIAL,
    EXIT_USAGE,
    Printer,
    PasswordResolver,
    classify_error,
    collect_inputs,
)


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="pdf2word-split",
        description="把 PDF 按页码拆成多个 PDF：纯页面级操作，不解析文字、不做 OCR，扫描件也能拆。",
    )
    p.add_argument("inputs", nargs="+", help="PDF 文件或文件夹，可混合指定多个")
    p.add_argument("-o", "--output", metavar="目录", help="输出目录，默认与源文件同目录")

    rule = p.add_mutually_exclusive_group()
    rule.add_argument(
        "-p",
        "--pages",
        metavar="范围",
        help="页码范围，如 1-3,5,8-10；也支持 7-（到末页）、-5（从首页起）、全部",
    )
    rule.add_argument("-e", "--every", type=int, metavar="N", help="固定每 N 页一份")
    rule.add_argument("-n", "--parts", type=int, metavar="份数", help="按份数均分")

    p.add_argument("-r", "--recursive", action="store_true", help="文件夹递归查找 PDF")
    p.add_argument("--password", metavar="密码", help="加密 PDF 的打开密码")
    p.add_argument(
        "--no-prompt", action="store_true", help="遇到加密文件时不交互询问密码，直接记为失败"
    )
    p.add_argument("-j", "--jobs", type=int, default=1, metavar="N", help="并发拆分的文件数，默认 1")
    p.add_argument("--dry-run", action="store_true", help="只算不拆：打印每个文件会拆成几份、叫什么名字")
    p.add_argument("--report", metavar="文件.json", help="把详细结果导出为 JSON")
    p.add_argument("-q", "--quiet", action="store_true", help="只输出错误与最终汇总")
    p.add_argument("--version", action="version", version=f"pdf2word-split {__version__}")
    return p


def _mode_and_params(args) -> tuple:
    """把三种参数写法归一成 (mode, spec, every, parts)。"""
    if args.pages is not None:
        return MODE_RANGES, args.pages, None, None
    if args.every is not None:
        return MODE_EVERY, "", args.every, None
    if args.parts is not None:
        return MODE_PARTS, "", None, args.parts
    raise ValueError("需要指定拆分规则：--pages / --every / --parts 三者之一")


def run_split(
    source: str,
    password: Optional[str],
    pages: int,
    out_dir: Optional[str],
    mode: str,
    spec: str,
    every: Optional[int],
    parts: Optional[int],
    dry_run: bool = False,
) -> TaskResult:
    """拆一个文件。异常一律转成 TaskResult，不外抛。"""
    try:
        plan = build_plan(pages, mode=mode, spec=spec, every=every, parts=parts)
    except Pdf2WordError as exc:
        return TaskResult(
            source=source,
            status=classify_error(exc),
            error_code=exc.code,
            message=exc.message,
            detail=exc.detail or "",
        )

    if dry_run:
        return TaskResult(
            source=source,
            status="ok",
            message=plan.describe(),
            stats={"pages": pages, "parts": plan.count, "outputs": [], "description": plan.describe()},
        )

    try:
        stats = split_pdf(source, out_dir, plan, password=password)
        return TaskResult(
            source=source,
            status="ok",
            output=stats["output"],
            message=f"拆成 {stats['parts']} 份",
            stats=stats,
        )
    except Pdf2WordError as exc:
        return TaskResult(
            source=source,
            status=status_for_error(exc),
            error_code=exc.code,
            message=exc.message,
            detail=exc.detail or "",
        )
    except Exception as exc:  # 兜底：任何意外都不许中断整批
        return TaskResult(
            source=source,
            status="failed",
            error_code="internal",
            message=f"拆分时发生未预期的错误：{type(exc).__name__}",
            detail=str(exc),
        )


def print_result(printer: Printer, result: TaskResult) -> None:
    name = result.name
    if result.status == "ok":
        parts = result.stats.get("parts", 0)
        printer.info(f"  {printer.green('成功')}  {name}  " + printer.dim(f"{result.message}"))
        for path in result.stats.get("outputs", []):
            printer.info(printer.dim(f"        {os.path.basename(path)}"))
    elif result.status == "skipped":
        printer.out(f"  {printer.red('跳过')}  {name}  {result.message}")
    else:
        printer.out(f"  {printer.red('失败')}  {name}  {result.message}")


def print_summary(printer: Printer, report: BatchReport, dry_run: bool = False) -> None:
    total_parts = sum(r.stats.get("parts", 0) for r in report.results if r.status == "ok")
    printer.out()
    printer.out("=" * 60)
    verb = "将拆出" if dry_run else "共拆出"
    printer.out(
        f"共 {report.total} 个文件："
        f"{printer.green(str(report.ok_count) + ' 成功')}，"
        f"{printer.yellow(str(report.skipped_count) + ' 跳过')}，"
        f"{printer.red(str(report.failed_count) + ' 失败')}，"
        f"{verb} {total_parts} 份，耗时 {report.seconds:.1f}s"
    )
    for status, label in (("skipped", "跳过的文件"), ("failed", "失败的文件")):
        items = report.by_status(status)
        if not items:
            continue
        printer.out()
        printer.out(f"{label}：")
        for r in items:
            printer.out(f"  - {r.name}：{r.message}")
            if r.detail:
                printer.out(printer.dim(f"      {r.detail}"))


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        mode, spec, every, parts = _mode_and_params(args)
    except ValueError as exc:
        parser.error(str(exc))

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

    # 与 cli/main.py、cli/xlsx.py 保持一致：每批开跑前清空占位。
    # 早先只有这里漏了，同进程内第二次调用（脚本/测试复用 main()）会带着
    # 上一批的占位，导致本该叫「报告_第01-03页.pdf」的分段无谓跳号。
    reset_reservations()

    report = BatchReport()
    t0 = time.time()

    printer.info(f"共找到 {len(files)} 个 PDF，开始预检…")

    ready = []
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
                status="failed",
                error_code="internal",
                message=f"预检时发生未预期的错误：{type(exc).__name__}",
                detail=str(exc),
            )
            report.add(result)
            print_result(printer, result)
            continue

        if not args.quiet:
            note = f"{info.pages} 页 · {info.name}"
            if info.encrypted:
                note += " · 已加密"
            printer.info(printer.dim(f"  预检通过  {note}"))
        ready.append((source, password, info.pages))

    if ready:
        printer.info(f"\n开始拆分 {len(ready)} 个文件…")
        kwargs = dict(
            out_dir=args.output, mode=mode, spec=spec, every=every, parts=parts, dry_run=args.dry_run
        )
        if args.jobs == 1:
            for source, password, pages in ready:
                result = run_split(source, password, pages, **kwargs)
                report.add(result)
                print_result(printer, result)
        else:
            with ThreadPoolExecutor(max_workers=args.jobs) as pool:
                futures = {
                    pool.submit(run_split, source, password, pages, **kwargs): source
                    for source, password, pages in ready
                }
                for fut in as_completed(futures):
                    result = fut.result()
                    report.add(result)
                    print_result(printer, result)

    report.seconds = time.time() - t0
    if args.dry_run:
        printer.out()
        printer.out(printer.yellow("（--dry-run 模式，未写出任何文件）"))
    print_summary(printer, report, dry_run=args.dry_run)

    if args.report:
        report.to_json(args.report)
        printer.out(f"\n详细报告已写入：{os.path.abspath(args.report)}")

    if report.failed_count or report.skipped_count:
        return EXIT_PARTIAL
    return EXIT_OK


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
