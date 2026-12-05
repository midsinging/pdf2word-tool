# -*- coding: utf-8 -*-
"""
回归测试：用五份真实样本跑新工程，并与原型实测数据逐项对比。

用法：
    python scripts/run_samples.py                # 默认只转前 6 页，与原型口径一致
    python scripts/run_samples.py --max-pages 0  # 转全部页
    python scripts/run_samples.py --baseline ../pdf2word_test/report_v2.json

对比口径：页数、段落数、字符数、合并行数、表格数、合并/断开次数、OCR 置信度。
任何一项不一致都会打印出来并让脚本以非零码退出。
"""

from __future__ import annotations

import argparse
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from pdf2word.core.pipeline import convert  # noqa: E402
from pdf2word.infra.naming import release, reserve_output_path, reset_reservations  # noqa: E402

DEFAULT_BASELINE = os.path.join(ROOT, "..", "pdf2word_test", "report_v2.json")
OUT_DIR = os.path.join(ROOT, "_regression_out")

LOCAL_CONFIG = os.path.join(ROOT, "local_samples.json")


def load_regression_samples() -> dict:
    """
    五份真实样本的路径不入库（含用户名、车牌号、政务文件名），
    从 local_samples.json 的 "regression" 段读；没有这个文件就跳过。

    结构见 local_samples.example.json：
        {"regression": {"A_公文": "D:/...", ...}}
    """
    if not os.path.exists(LOCAL_CONFIG):
        return {}
    try:
        with open(LOCAL_CONFIG, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError) as exc:
        print(f"[警告] local_samples.json 读取失败：{exc}")
        return {}
    items = data.get("regression") or {}
    return {k: v for k, v in items.items() if isinstance(v, str) and v}

# 参与对比的字段
COMPARE_KEYS = [
    "pages",
    "text_pages",
    "scanned_pages",
    "paragraphs",
    "chars",
    "merged_lines",
    "tables",
    "table_cells",
    "table_titles_recovered",
    "merge_yes",
    "merge_no",
    "ocr_avg",
    "ocr_min",
]

# 浮点字段允许的误差
TOLERANCE = {"ocr_avg": 0.005, "ocr_min": 0.005}

# 已知且已核过的差异：算法有意改动导致，不算回归。
# 每条都要写清"为什么可以接受"，否则下一个接手的人会以为是漏掉的 bug。
KNOWN_DIFFS = {
    "F_扫描_表格扫描件": {
        "fields": {
            "tables": (0, 1),
            "table_cells": (0, 253),
            "paragraphs": (71, 58),
            "chars": (2030, 1953),
            "merged_lines": (116, 103),
            "merge_no": (65, 52),
        },
        "why": (
            "2026-12-05 扫描件表格重建：第 5 页是横排汇总表被竖着扫进来的，"
            "以前被压成横竖混排的段落（不可读），现在自动转正并重建为 23 行 × 11 列表格。"
            "段落少 13 段、字符少 77 字，差额进了表格单元格 —— 内容没丢，只是换了容器。"
        ),
    },
    "B_表格_燃气汇编": {
        "fields": {"tables": (3, 2), "table_cells": (34, 48)},
        "why": (
            "2026-12-05 修 split_inconsistent_table：原判据按「哪些格子非空」切表，"
            "把序号页那块被边框框住的正文（伪表格）切成 2 张；改为按行长度切表后成为 1 张。"
            "字号/段落/字符数完全不变（53 段 / 4117 字），属容器形态变化，非内容丢失。"
        ),
    },
}


def load_baseline(path):
    if not path or not os.path.exists(path):
        return {}
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def compare(new, old):
    """返回不一致项列表 [(字段, 原型值, 新值)]。"""
    diffs = []
    for key in COMPARE_KEYS:
        if key not in old:
            continue
        a, b = old[key], new.get(key)
        tol = TOLERANCE.get(key)
        if tol is not None and isinstance(a, (int, float)) and isinstance(b, (int, float)):
            if abs(a - b) > tol:
                diffs.append((key, a, b))
        elif a != b:
            diffs.append((key, a, b))
    return diffs


def main(argv=None):
    ap = argparse.ArgumentParser(description="五份真实样本回归测试")
    ap.add_argument("--max-pages", type=int, default=6, help="每份只转前 N 页，0 表示全部")
    ap.add_argument("--baseline", default=DEFAULT_BASELINE, help="原型实测报告 JSON")
    ap.add_argument("--out", default=OUT_DIR, help="输出目录")
    args = ap.parse_args(argv)

    max_pages = args.max_pages or None
    baseline = load_baseline(args.baseline)

    samples = load_regression_samples()
    if not samples:
        print("没有配置真实样本，跳过。")
        print("做法：把 local_samples.example.json 复制成 local_samples.json，填上 regression 段的路径。")
        print("（本脚本只用于对照原型数据；单测与验收不依赖它。）")
        return 2

    os.makedirs(args.out, exist_ok=True)
    reset_reservations()

    report = {}
    all_diffs = {}

    for tag, path in samples.items():
        print("=" * 72)
        print(f"转换 {tag}")
        print("=" * 72)
        if not os.path.exists(path):
            print("  [跳过] 样本文件不存在")
            report[tag] = {"error": "sample_missing"}
            continue

        out_path = reserve_output_path(path, args.out)
        try:
            stats = convert(path, out_path, max_pages=max_pages)
        except Exception as exc:
            print(f"  [失败] {type(exc).__name__}: {exc}")
            release(out_path)
            report[tag] = {"error": f"{type(exc).__name__}: {exc}"}
            continue

        report[tag] = stats

        print(f"  页数 {stats['pages']}（文字 {stats['text_pages']} / 扫描 {stats['scanned_pages']}）")
        print(f"  段落 {stats['paragraphs']}，字符 {stats['chars']}，合并行 {stats['merged_lines']}")
        print(f"  表格 {stats['tables']}，单元格 {stats['table_cells']}")
        if stats.get("ocr_avg") is not None:
            print(
                f"  OCR 平均 {stats['ocr_avg']}，最低 {stats['ocr_min']}，"
                f"低于 0.8 的段落 {stats.get('ocr_below_08', 0)} 个"
            )
        if stats.get("photo_avg") is not None:
            print(f"  翻拍可能性 平均 {stats['photo_avg']}，最高 {stats['photo_max']}")
        print(f"  耗时 {stats['seconds']}s -> {stats['output']}")

        hints = stats.get("hints") or {}
        if hints.get("messages"):
            print(f"  分档：{hints.get('label')}")
            for m in hints["messages"]:
                print(f"    - {m}")

        old = baseline.get(tag)
        if old:
            diffs = compare(stats, old)
            known = KNOWN_DIFFS.get(tag, {})
            expected = known.get("fields", {})
            unexpected, tolerated = [], []
            for key, a, b in diffs:
                if expected.get(key) == (a, b):
                    tolerated.append(key)
                else:
                    unexpected.append((key, a, b))

            if tolerated:
                print(f"  [已知差异，已核对] {', '.join(tolerated)}")
                print(f"    原因：{known.get('why', '')}")
            if unexpected:
                all_diffs[tag] = unexpected
                print("  [与原型不一致]")
                for key, a, b in unexpected:
                    print(f"    {key}: 原型 {a} -> 新工程 {b}")
            elif not tolerated:
                print("  [与原型一致]")

    report_path = os.path.join(args.out, "regression_report.json")
    with open(report_path, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    print()
    print("=" * 72)
    if not baseline:
        print("未提供原型基线，仅记录新工程结果。")
    elif all_diffs:
        print(f"发现 {len(all_diffs)} 份样本与原型不一致：{', '.join(all_diffs)}")
    else:
        note = f"（另有 {len(KNOWN_DIFFS)} 份已知差异已在上面标注原因）" if KNOWN_DIFFS else ""
        print(f"五份样本无回归{note}。")
    print(f"报告已写入：{report_path}")

    return 1 if all_diffs else 0


if __name__ == "__main__":
    sys.exit(main())
