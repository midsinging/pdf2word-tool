# -*- coding: utf-8 -*-
"""
跑「PDF 转 Excel」验收：用现有样本真跑一遍导出，把"应该是什么样"落成可计算断言。

用法：
    python scripts/run_xlsx_acceptance.py                 # 全部
    python scripts/run_xlsx_acceptance.py --only 扫描      # 只跑 id/类别含该子串的
    python scripts/run_xlsx_acceptance.py --keep          # 保留导出的 xlsx（默认保留）

产物：
    samples/xlsx_acceptance_report.json   逐样本结论
    samples/xlsx_acceptance_out/          导出的 xlsx，供人工打开核对

与 run_acceptance.py 的关系：
    那个脚本验的是"转 Word"的口径（段落顺序、docx 表格形状）；
    这个脚本验的是"转 Excel"的口径（工作表数、表头、行数、前导零、合并行为）。
    两者共用同一批样本文件，互不干扰，也不要互相替代。

判定口径：
    passed=True   断言成立
    passed=False  断言不成立（真失败）
    passed=None   真实排版样本，自动只记录统计，需人工打开看（不假装通过）
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import openpyxl  # noqa: E402

from pdf2word.core.xlspipeline import convert  # noqa: E402
from pdf2word.infra.errors import NoTableFoundError, Pdf2WordError  # noqa: E402
from pdf2word.infra.naming import reset_reservations  # noqa: E402

MANIFEST = os.path.join(ROOT, "samples", "manifest.json")
OUT_DIR = os.path.join(ROOT, "samples", "xlsx_acceptance_out")
REPORT = os.path.join(ROOT, "samples", "xlsx_acceptance_report.json")

# 每个样本想验什么。file 用 manifest 里的 id，取实际路径。
CASES = [
    {
        "id": "xlsx_cross_page_merge",
        "sample": "cross_page_table_header",
        "category": "跨页表格",
        "check": "两页重复表头合成一个工作表，表头只留一行，45 行数据不丢",
        "expect": {"sheets": 1, "rows": 46, "cols": 8, "data_rows": 45, "merged": 1},
    },
    {
        "id": "xlsx_cross_page_no_header",
        "sample": "cross_page_table_plain",
        "category": "跨页表格",
        "check": "续页没印表头时不猜，保持两个工作表（内容一行不丢）",
        "expect": {"sheets": 2, "merged": 0, "total_rows": 46},
    },
    {
        "id": "xlsx_text_no_merge_flag",
        "sample": "cross_page_table_header",
        "category": "跨页表格",
        "check": "--no-merge 时回到两个工作表，方便逐页核对",
        "merge": False,
        "expect": {"sheets": 2, "merged": 0},
    },
    {
        "id": "xlsx_scan_bordered",
        "sample": "scan_table_bordered",
        "category": "扫描件表格",
        "check": "扫描件带框表格重建后导出 29 行 × 8 列，表头含『序号』",
        "expect": {"sheets": 1, "rows": 29, "cols": 8, "header_has": "序号", "scan_tables": 1},
    },
    {
        "id": "xlsx_scan_skewed",
        "sample": "scan_table_skewed",
        "category": "扫描件表格",
        "check": "倾斜 2° 时拒绝重建：不硬凑一张错表，报 no_table",
        "expect": {"raises": "no_table"},
    },
    {
        "id": "xlsx_scan_borderless",
        "sample": "scan_table_borderless",
        "category": "扫描件表格",
        "check": "无框表格看不出表：报 no_table，不假装成功",
        "expect": {"raises": "no_table"},
    },
    {
        "id": "xlsx_text_only",
        "sample": "with_images",
        "category": "无表格",
        "check": "纯图文页没有表：报 no_table，不留空文件",
        "expect": {"raises": "no_table"},
    },
    {
        "id": "xlsx_two_column",
        "sample": "two_column",
        "category": "无表格",
        "check": "双栏正文没有表：报 no_table",
        "expect": {"raises": "no_table"},
    },
    {
        "id": "xlsx_encrypted",
        "sample": "encrypted_aes128",
        "category": "加密文件",
        # 这份加密样本是双栏正文，本身没有表 —— 所以正确的结局是"解密成功但报 no_table"。
        # 要验的是密码链路：绝不能报 encrypted / wrong_password / corrupted。
        "check": "给对密码能打开；无表则明确报 no_table，不算失败",
        "expect": {"ok_or_no_table": True},
    },
    {
        "id": "xlsx_mixed_text_table",
        "sample": "mixed_text_table",
        "category": "正文表格混排",
        # 这是「转 Excel 只导表格」的主验收：同一页上表格上下的正文、标题、
        # 表说明、落款，一个字都不许出现在工作簿里。
        "check": "只导表格：1 张表 6 行 4 列，同页正文/标题/落款一个字都不进工作簿",
        "expect": {
            "sheets": 1,
            "rows": 6,
            "cols": 4,
            "data_rows": 5,
            "header_has": "单位名称",
            "no_prose": ["各部门", "特此通知", "综合科", "台账报送情况", "关于做好", "确认后报送"],
        },
    },
    {
        "id": "xlsx_real_cross_page",
        "sample": "real_cross_page_table",
        "category": "真实排版",
        "check": "人工打开看：列是否对齐、有没有把段落当成表",
        "expect": {"manual": True},
    },
    {
        "id": "xlsx_real_rotated_scan",
        "sample": "real_rotated_scan_table",
        "category": "真实排版",
        # 2026-12-05 改：这份公文有两张横排附件表（汇总表 + 明细表），都在第 5、6 页。
        # 旧版本只转正第 5 页、只认出 1 张表 —— 判据当时按 1 张写，等于把 bug 当成了预期。
        "check": "两页都转正、两张表都重建（汇总表 23×11 / 明细表 8×20）并各占一个工作表",
        "expect": {"ok": True, "min_sheets": 2, "min_cols": 8, "scan_tables": 2},
    },
]


def _load_samples() -> dict:
    with open(MANIFEST, encoding="utf-8") as f:
        return {s["id"]: s for s in json.load(f)["samples"]}


def _resolve(path: str) -> str:
    return path if os.path.isabs(path) else os.path.join(ROOT, path)


def _read_first_sheet(path: str) -> dict:
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    header = [
        ("" if c.value is None else str(c.value)).strip()
        for c in ws[1]
    ]
    return {
        "sheets": len(wb.sheetnames),
        "sheet_names": wb.sheetnames,
        "rows": ws.max_row,
        "cols": ws.max_column,
        "header": header,
        "first_cell": None if ws["A2"].value is None else ws["A2"].value,
        "first_cell_type": ws["A2"].data_type,
        "freeze": ws.freeze_panes,
        "filter": ws.auto_filter.ref,
    }


def _all_cell_text(path: str) -> str:
    """把工作簿里所有非空单元格拼成一段文本，用来验证"正文有没有混进来"。"""
    wb = openpyxl.load_workbook(path)
    parts = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    parts.append(str(cell.value))
    return " ".join(parts)


def run_case(case: dict, samples: dict) -> dict:
    info = samples.get(case["sample"])
    item = {
        "id": case["id"],
        "category": case["category"],
        "sample": case["sample"],
        "check": case["check"],
    }
    if not info or not os.path.exists(_resolve(info["file"])):
        item.update({"value": "样本不存在，跳过", "passed": None})
        return item

    path = _resolve(info["file"])
    expect = case.get("expect", {})
    out = os.path.join(OUT_DIR, case["id"] + ".xlsx")
    if os.path.exists(out):
        os.remove(out)

    reset_reservations()
    t0 = time.time()
    try:
        stats = convert(
            path,
            out,
            password=info.get("password"),
            merge=case.get("merge", True),
        )
    except Pdf2WordError as exc:
        item["seconds"] = round(time.time() - t0, 2)
        got = {"error": exc.code, "detail": exc.detail or ""}
        item["got"] = got
        if "raises" in expect:
            ok = expect["raises"] == exc.code
            item.update(
                {
                    "value": f"按预期拒绝：{exc.code}（{exc.detail or ''}）",
                    "passed": ok,
                }
            )
        elif expect.get("ok_or_no_table") and isinstance(exc, NoTableFoundError):
            item.update(
                {
                    "value": f"解密成功，文件本身没表（{exc.code}），密码链路正常",
                    "passed": True,
                }
            )
        else:
            item.update({"value": f"意外失败：{exc.code} {exc.message}", "passed": False})
        return item

    item["seconds"] = round(time.time() - t0, 2)
    sheet = _read_first_sheet(stats["output"])
    item["got"] = {
        "sheets": stats["sheets"],
        "tables": stats["tables"],
        "rows": stats["rows"],
        "data_rows": stats["data_rows"],
        "cols": stats["cols"],
        "merged_tables": stats["merged_tables"],
        "scan_tables": stats["scan_tables"],
        "first_sheet": sheet,
    }
    item["output"] = os.path.relpath(stats["output"], ROOT)
    item["hints"] = stats["hints"]["messages"]

    if "raises" in expect:
        item.update({"value": f"预期报 {expect['raises']}，实际导出成功", "passed": False})
        return item

    if expect.get("manual"):
        item.update(
            {
                "value": f"{stats['sheets']} 个工作表 / {stats['tables']} 张表 / "
                         f"{stats['data_rows']} 行 / 首个工作表 {sheet['rows']}×{sheet['cols']}",
                "passed": None,
                "needs_manual": True,
            }
        )
        return item

    failures = []
    if expect.get("ok") and stats["sheets"] < 1:
        failures.append("没有工作表")
    if "sheets" in expect and stats["sheets"] != expect["sheets"]:
        failures.append(f"工作表数 {stats['sheets']} != {expect['sheets']}")
    if "min_sheets" in expect and stats["sheets"] < expect["min_sheets"]:
        failures.append(f"工作表数不足 {expect['min_sheets']}")
    if "rows" in expect and sheet["rows"] != expect["rows"]:
        failures.append(f"首个工作表行数 {sheet['rows']} != {expect['rows']}")
    if "cols" in expect and sheet["cols"] != expect["cols"]:
        failures.append(f"列数 {sheet['cols']} != {expect['cols']}")
    if "min_cols" in expect and sheet["cols"] < expect["min_cols"]:
        failures.append(f"列数不足 {expect['min_cols']}")
    if "data_rows" in expect and stats["data_rows"] != expect["data_rows"]:
        failures.append(f"数据行 {stats['data_rows']} != {expect['data_rows']}")
    if "merged" in expect and stats["merged_tables"] != expect["merged"]:
        failures.append(f"合并数 {stats['merged_tables']} != {expect['merged']}")
    if "scan_tables" in expect and stats["scan_tables"] != expect["scan_tables"]:
        failures.append(f"扫描件表格 {stats['scan_tables']} != {expect['scan_tables']}")
    if "total_rows" in expect and stats["rows"] != expect["total_rows"]:
        failures.append(f"总行数 {stats['rows']} != {expect['total_rows']}")
    if "header_has" in expect and not any(expect["header_has"] in h for h in sheet["header"]):
        failures.append(f"表头里找不到『{expect['header_has']}』")
    if "no_prose" in expect:
        joined = _all_cell_text(stats["output"])
        leaked = [kw for kw in expect["no_prose"] if kw in joined]
        if leaked:
            failures.append(f"正文混进了工作簿：{'、'.join(leaked)}")

    # 所有样本都该满足的硬要求：表头冻结 + 前导零不丢
    if sheet["freeze"] != "A2":
        failures.append("表头未冻结")
    if sheet["first_cell_type"] == "n" and str(sheet["first_cell"]).startswith("0"):
        failures.append("前导零被转成了数字")

    item["failures"] = failures
    item["value"] = (
        f"{stats['sheets']} 个工作表 / {stats['data_rows']} 行 / "
        f"{sheet['rows']}×{sheet['cols']}"
        + (f"；问题：{'；'.join(failures)}" if failures else "")
    )
    item["passed"] = not failures
    return item


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="跑 PDF 转 Excel 验收")
    ap.add_argument("--only", default="", help="只跑 id 或类别里含该子串的用例")
    args = ap.parse_args(argv)

    samples = _load_samples()
    cases = CASES
    if args.only:
        cases = [c for c in cases if args.only in c["id"] or args.only in c["category"]]

    if os.path.isdir(OUT_DIR):
        for name in os.listdir(OUT_DIR):
            if name.lower().endswith(".xlsx"):
                try:
                    os.remove(os.path.join(OUT_DIR, name))
                except OSError:
                    pass
    os.makedirs(OUT_DIR, exist_ok=True)

    results = [run_case(c, samples) for c in cases]
    report = {
        "generated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "total": len(results),
        "passed": sum(1 for r in results if r.get("passed") is True),
        "failed": sum(1 for r in results if r.get("passed") is False),
        "needs_manual": sum(1 for r in results if r.get("passed") is None),
        "results": results,
    }
    with open(REPORT, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    for r in results:
        mark = {True: "通过", False: "不通过", None: "待人工"}.get(r.get("passed"), "?")
        print(f"[{mark}] {r['category']:<8} {r['id']:<28} {r.get('value', '')}")

    print()
    print(
        f"共 {report['total']} 个：通过 {report['passed']}，"
        f"不通过 {report['failed']}，待人工 {report['needs_manual']}"
    )
    print("报告：samples/xlsx_acceptance_report.json")
    return 0 if report["failed"] == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
