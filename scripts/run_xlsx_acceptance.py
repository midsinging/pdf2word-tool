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
        "check": "两页重复表头合成一张表（在全文工作表里占一段），表头只留一行，45 行数据不丢",
        "expect": {"blocks": 1, "block_rows": 46, "block_cols": 8, "data_rows": 45, "merged": 1},
    },
    {
        "id": "xlsx_cross_page_no_header",
        "sample": "cross_page_table_plain",
        "category": "跨页表格",
        "check": "续页没印表头时不猜，保持两张表（内容一行不丢）",
        "expect": {"blocks": 2, "data_rows": 44, "merged": 0},
    },
    {
        "id": "xlsx_text_no_merge_flag",
        "sample": "cross_page_table_header",
        "category": "跨页表格",
        "check": "--no-merge 时两张表依次排在工作表里，方便逐页核对",
        "merge": False,
        "expect": {"blocks": 2, "merged": 0},
    },
    {
        "id": "xlsx_scan_bordered",
        "sample": "scan_table_bordered",
        "category": "扫描件表格",
        "check": "扫描件带框表格重建后导出 29 行 × 8 列，表头含『序号』",
        "expect": {"blocks": 1, "block_rows": 29, "block_cols": 8, "header_has": "序号", "scan_tables": 1},
    },
    {
        "id": "xlsx_scan_skewed",
        "sample": "scan_table_skewed",
        "category": "扫描件表格",
        # 2026-12-06（二期）口径变了：2° 歪页不再一拒了之，先转正再找表。
        # 判据跟着改成"转正后能出 8 列的表"，别再锁旧口径（踩过一次）。
        "check": "倾斜 2° 时先转正再重建：应出 1 张 8 列的表",
        "expect": {"blocks": 1, "block_cols": 8, "scan_tables": 1, "header_has": "序号"},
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
        # 2026-12-05 起产品口径改为**全文导出**（照 WPS）：正文、标题、落款
        # 与表格都进同一张工作表。这里锁住"一个字都不许丢"：
        # 正文里的口径说明通常就在表格上下，漏了用户汇总就会算错。
        "check": "全文导出：正文/标题/落款与 1 张表（6 行 4 列）都在，按原文顺序",
        "expect": {
            "blocks": 1,
            "block_rows": 6,
            "block_cols": 4,
            "header_has": "单位名称",
            "prose_has": ["各部门", "特此通知", "综合科", "台账报送情况", "关于做好", "确认后报送"],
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
        "check": "两页都转正、两张表都重建（汇总表 23×11 / 明细表 8×20）并都在工作表里",
        "expect": {"ok": True, "blocks": 2, "min_block_cols": 8, "scan_tables": 2},
    },
]


def _load_samples() -> dict:
    with open(MANIFEST, encoding="utf-8") as f:
        return {s["id"]: s for s in json.load(f)["samples"]}


def _resolve(path: str) -> str:
    return path if os.path.isabs(path) else os.path.join(ROOT, path)


def _read_sheet(path: str) -> dict:
    """读单 Sheet 全文工作簿，并切出「表块」（前后被空行隔开、多列有值的段）。"""
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    blocks = []
    seg = []

    def _flush():
        if not seg:
            return
        multi = [
            r for r in seg
            if sum(1 for c in r if c.value is not None) >= 2
        ]
        if not multi:
            return  # 纯正文段，不是表
        cols = max(
            (max((c.column for c in r if c.value is not None), default=0) for r in seg),
            default=0,
        )
        header = [("" if c.value is None else str(c.value)).strip() for c in seg[0]]
        blocks.append({"rows": len(seg), "cols": cols, "header": header, "start": seg[0][0].row})

    for row in ws.iter_rows():
        if all(c.value is None for c in row):
            _flush()
            seg = []
        else:
            seg.append(row)
    _flush()

    return {
        "sheets": len(wb.sheetnames),
        "sheet_names": wb.sheetnames,
        "rows": ws.max_row,
        "cols": ws.max_column,
        "blocks": blocks,
        "block_count": len(blocks),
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
    sheet = _read_sheet(stats["output"])
    item["got"] = {
        "sheets": stats["sheets"],
        "tables": stats["tables"],
        "rows": stats["rows"],
        "data_rows": stats["data_rows"],
        "cols": stats["cols"],
        "merged_tables": stats["merged_tables"],
        "scan_tables": stats["scan_tables"],
        "sheet": {k: sheet[k] for k in ("sheets", "rows", "cols", "block_count")},
        "blocks": [
            {"rows": b["rows"], "cols": b["cols"], "header": b["header"][:4]}
            for b in sheet["blocks"]
        ],
    }
    item["output"] = os.path.relpath(stats["output"], ROOT)
    item["hints"] = stats["hints"]["messages"]

    if "raises" in expect:
        item.update({"value": f"预期报 {expect['raises']}，实际导出成功", "passed": False})
        return item

    if expect.get("manual"):
        item.update(
            {
                "value": f"{stats['tables']} 张表 / {stats['data_rows']} 行 / "
                         f"工作表 {sheet['rows']}×{sheet['cols']} / 表块 {sheet['block_count']} 个",
                "passed": None,
                "needs_manual": True,
            }
        )
        return item

    failures = []
    blocks = sheet["blocks"]

    if expect.get("ok") and not blocks:
        failures.append("工作表里没有表块")
    if "blocks" in expect and len(blocks) != expect["blocks"]:
        failures.append(f"表块数 {len(blocks)} != {expect['blocks']}")
    if "block_rows" in expect:
        got = blocks[0]["rows"] if blocks else 0
        if got != expect["block_rows"]:
            failures.append(f"首表行数 {got} != {expect['block_rows']}")
    if "block_cols" in expect:
        got = blocks[0]["cols"] if blocks else 0
        if got != expect["block_cols"]:
            failures.append(f"首表列数 {got} != {expect['block_cols']}")
    if "min_block_cols" in expect:
        got = min((b["cols"] for b in blocks), default=0)
        if got < expect["min_block_cols"]:
            failures.append(f"最窄表块列数 {got} < {expect['min_block_cols']}")
    if "data_rows" in expect and stats["data_rows"] != expect["data_rows"]:
        failures.append(f"数据行 {stats['data_rows']} != {expect['data_rows']}")
    if "merged" in expect and stats["merged_tables"] != expect["merged"]:
        failures.append(f"合并数 {stats['merged_tables']} != {expect['merged']}")
    if "scan_tables" in expect and stats["scan_tables"] != expect["scan_tables"]:
        failures.append(f"扫描件表格 {stats['scan_tables']} != {expect['scan_tables']}")
    if "header_has" in expect:
        wanted = expect["header_has"]
        if not any(wanted in h for b in blocks for h in b["header"]):
            failures.append(f"表头里找不到『{wanted}』")
    if "prose_has" in expect:
        joined = _all_cell_text(stats["output"])
        missing = [kw for kw in expect["prose_has"] if kw not in joined]
        if missing:
            failures.append(f"正文缺失（全文导出不许丢）：{'、'.join(missing)}")

    item["failures"] = failures
    item["value"] = (
        f"工作表 {sheet['rows']}×{sheet['cols']} / 表块 {len(blocks)} 个 / "
        f"{stats['data_rows']} 数据行"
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
