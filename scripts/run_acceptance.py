# -*- coding: utf-8 -*-
"""
跑验收：按 samples/manifest.json 逐份转换，把"推定的验收标准"变成实测结论。

用法：
    python scripts/run_acceptance.py                 # 全部
    python scripts/run_acceptance.py --only 双栏      # 只跑某类
    python scripts/run_acceptance.py --keep-docx     # 保留转出的 docx 供人工核对

产物：
    samples/acceptance_report.json   逐样本结论
    samples/acceptance_out/          转出的 docx（默认保留，便于人工抽查）
    samples/acceptance_out/*.png     逐页渲染图，比对排版用

判定口径：每个样本的 expect.auto_check 尽量落成可计算断言；
算不出来的（真实排版）只记录统计，标 needs_manual，不假装通过。
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from pdf2word.core.pipeline import convert  # noqa: E402
from pdf2word.infra.errors import Pdf2WordError  # noqa: E402
from pdf2word.infra.naming import reset_reservations  # noqa: E402
from pdf2word.infra.probe import probe  # noqa: E402

MANIFEST = os.path.join(ROOT, "samples", "manifest.json")
OUT_DIR = os.path.join(ROOT, "samples", "acceptance_out")
PAGE_MARK = re.compile(r"\[([PT])(\d{2})\]")


def _resolve(path: str) -> str:
    return path if os.path.isabs(path) else os.path.join(ROOT, path)


def _docx_text(docx_path: str):
    """返回 (段落文本列表, 表格列表[每张表的行数列数])。"""
    from docx import Document

    doc = Document(docx_path)
    paragraphs = [p.text for p in doc.paragraphs]
    tables = []
    for t in doc.tables:
        col_counts = {len(row.cells) for row in t.rows}
        tables.append({"rows": len(t.rows), "cols": max(col_counts) if col_counts else 0})
    return paragraphs, tables


def _mark_order(paragraphs):
    """
    从 docx 段落里抽出 [Pnn]/[Tnn] 编号，按首次出现去重。

    为什么要去重：若实现把左右栏同一水平行合并，同一编号会出现两次
    （一次在合并段的开头，一次在句子中间）。去重后才能公平判断顺序。
    """
    seq, seen = [], set()
    for text in paragraphs:
        for kind, num in PAGE_MARK.findall(text):
            key = (kind, int(num))
            if key not in seen:
                seen.add(key)
                seq.append(key)
    return seq


def _monotonic_violations(seq):
    bad = []
    for i in range(1, len(seq)):
        if seq[i][1] < seq[i - 1][1]:
            bad.append((seq[i - 1], seq[i]))
    return bad


def check_two_column(docx_path: str, info: dict) -> dict:
    paragraphs, tables = _docx_text(docx_path)
    seq = _mark_order(paragraphs)
    bad = _monotonic_violations(seq)
    expected_total = len(info.get("ground_truth", {}).get("reading_order", [])) or None
    return {
        "check": "阅读顺序单调递增",
        "marks_found": len(seq),
        "marks_expected": expected_total,
        "violations": len(bad),
        "first_violations": [[a[1], b[1]] for a, b in bad[:5]],
        "tables": len(tables),
        "value": f"{len(seq)} 段有序标记，{len(bad)} 处逆序",
        "passed": len(bad) == 0 and (expected_total is None or len(seq) >= expected_total * 0.9),
    }


def check_mixed_text_table(docx_path: str, info: dict) -> dict:
    """
    正文 + 表格混排：转 Word 时正文和表格都必须留着。

    这条与「转 Excel」互为对照 —— 同一份文件，Word 保留全文（段落 + 表格），
    Excel 只留表格。两边都验，才能说明"只导表格"是有意为之，而不是漏抓正文。
    """
    raw_paras, tables = _docx_text(docx_path)
    paras = [p.strip() for p in raw_paras if p.strip()]
    body = "\n".join(paras)
    n_tables = len(tables)
    gt = info.get("ground_truth", {})

    has_head = "各部门" in body
    has_tail = "特此通知" in body
    ok = (
        n_tables == gt.get("tables", 1)
        and len(paras) >= 5
        and has_head
        and has_tail
    )
    missing = [
        label
        for label, hit in (("开头称呼", has_head), ("结尾『特此通知』", has_tail))
        if not hit
    ]
    return {
        "check": "正文与表格都在（对照 Excel 只导表格）",
        "paragraphs": len(paras),
        "tables": n_tables,
        "value": f"{len(paras)} 段 / {n_tables} 表"
                 + (f"；缺：{'、'.join(missing)}" if missing else "；正文首尾都在"),
        "passed": ok,
    }


def check_with_images(docx_path: str, info: dict) -> dict:
    """
    图文混排：图片要真插进去、数量与尺寸对得上，且不能被误判成表格。

    判据（开工手册 13.6）：每页 1 张、共 4 张 inline 图；宽高与 PDF bbox 差 ≤2%。
    尺寸用 pt 比对 —— pdfplumber 的 bbox 单位就是 pt，1:1 换算时差多少一目了然。
    """
    import pdfplumber
    from docx import Document

    paragraphs, tables = _docx_text(docx_path)
    seq = _mark_order(paragraphs)
    bad = _monotonic_violations(seq)

    doc = Document(docx_path)
    shapes = [(doc.inline_shapes[i].width.pt, doc.inline_shapes[i].height.pt) for i in range(len(doc.inline_shapes))]

    expected = []
    with pdfplumber.open(_resolve(info["file"])) as pdf:
        for page in pdf.pages:
            for im in page.images:
                w, h = im["x1"] - im["x0"], im["bottom"] - im["top"]
                if w >= 12 and h >= 12:
                    expected.append((w, h))

    deviations = [
        max(abs(aw - ew) / ew, abs(ah - eh) / eh)
        for (ew, eh), (aw, ah) in zip(expected, shapes)
    ]
    count_ok = len(shapes) == len(expected)
    size_ok = bool(deviations) and max(deviations) <= 0.02
    passed = count_ok and size_ok and len(bad) == 0 and len(tables) == 0
    return {
        "check": "插图数量与尺寸（对照 PDF bbox），图片不被误判成表格",
        "marks_found": len(seq),
        "violations": len(bad),
        "tables": len(tables),
        "images": len(shapes),
        "expected_images": len(expected),
        "max_size_dev": round(max(deviations), 4) if deviations else None,
        "value": f"{len(shapes)}/{len(expected)} 张图，尺寸最大偏差 "
                 f"{(max(deviations) * 100):.1f}%" if deviations else f"{len(shapes)}/{len(expected)} 张图",
        "passed": passed,
    }


def check_cross_page_table(docx_path: str, info: dict) -> dict:
    """
    用"序号列是 01..45 这种两位数字"当基准数数据行，
    比按表头行数估算可靠（续页表头可能被合并、也可能被识别成新表）。
    """
    from docx import Document

    gt = info.get("ground_truth", {})
    want_cols = gt.get("columns", 8)
    want_rows = gt.get("rows", 45)

    doc = Document(docx_path)
    tables = []
    data_rows = 0
    seen_ids = set()
    for t in doc.tables:
        cols = max((len(row.cells) for row in t.rows), default=0)
        tables.append({"rows": len(t.rows), "cols": cols})
        for row in t.rows:
            cells = [c.text.strip() for c in row.cells]
            if cells and re.fullmatch(r"\d{2}", cells[0]):
                if cells[0] not in seen_ids:
                    seen_ids.add(cells[0])
                    data_rows += 1

    cols_ok = all(t["cols"] == want_cols for t in tables) if tables else False
    rows_ok = data_rows == want_rows

    return {
        "check": "跨页后列数一致、数据行不丢",
        "tables": len(tables),
        "table_shape": [[t["rows"], t["cols"]] for t in tables],
        "data_rows": data_rows,
        "expected_rows": want_rows,
        "expected_cols": want_cols,
        "value": f"{len(tables)} 张表 {[[t['rows'], t['cols']] for t in tables]}，"
                 f"数据行 {data_rows}/{want_rows}，列数 {[t['cols'] for t in tables]}",
        "passed": bool(tables) and cols_ok and rows_ok,
    }


def _section_layout(docx_path: str):
    """
    节方向列表 + 每张表落在第几个节（按 body 顺序数分节符）。

    方向值同 python-docx 的 WD_ORIENT：0=竖版、1=横版。
    横版表格页的验收就看这两样：内容横版的页必须进横节（Word 页面横放）。
    """
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(docx_path)
    orients = [int(s.orientation) for s in doc.sections]
    table_secs = []
    sec = 0
    for el in doc.element.body:
        if el.tag == qn("w:tbl"):
            table_secs.append(sec)
        elif el.tag == qn("w:p"):
            ppr = el.find(qn("w:pPr"))
            if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
                sec += 1
    return orients, table_secs


def check_scan_table(docx_path: str, stats: dict, info: dict) -> dict:
    """扫描件表格重建的三种预期：重建成功 / 明确拒绝（倾斜）/ 无框不硬凑。"""
    from docx import Document

    sid = info["id"]
    hints = " ".join((stats.get("hints") or {}).get("messages", []))
    rebuilt = stats.get("scan_tables", 0) or 0
    failed = stats.get("scan_table_failed") or {}
    doc = Document(docx_path)
    first = None
    if doc.tables:
        rows = [[c.text.strip() for c in r.cells] for r in doc.tables[0].rows]
        first = {"rows": len(rows), "cols": len(rows[0]), "header": rows[0][:4]}

    if sid.endswith("bordered"):
        gt = info.get("ground_truth", {})
        ok = (
            rebuilt >= 1
            and first is not None
            and first["cols"] == gt.get("columns")
            and first["rows"] == gt.get("rows")
            and "序号" in first["header"]
        )
        return {
            "check": "重建出 8 列 × 29 行的真表格",
            "rebuilt": rebuilt,
            "first_table": first,
            "value": f"重建 {rebuilt} 张；首表 {first['rows'] if first else 0}行×{first['cols'] if first else 0}列；表头 {first['header'] if first else []}",
            "passed": ok,
        }

    if sid.endswith("rotated_scan_table"):
        gt = info.get("ground_truth", {})
        # 这份公文第 5、6 页各有一张横排附件表（汇总表 / 明细表）。
        # 只要有一页没转正，第二张表就整页读成竖排乱码 —— 所以既要验转正页数，
        # 也要验"两张表都在"，只验首表会把旧 bug 当成合格。
        # 横版内容还必须进横节（Word 页面横放），挤回竖版页面就是没做完。
        tables = doc.tables
        second = None
        for t in tables[1:]:
            rows = [[c.text.strip() for c in r.cells] for r in t.rows]
            if rows:
                second = {"rows": len(rows), "cols": len(rows[0])}
                break
        orients, table_secs = _section_layout(docx_path)
        land_ok = bool(table_secs) and all(orients[s] == 1 for s in table_secs) and orients[-1] == 1
        ok = (
            (stats.get("rotated_pages") or 0) >= gt.get("rotated_pages", 2)
            and (stats.get("landscape_pages") or 0) >= 2
            and rebuilt >= gt.get("tables", 2)
            and len(tables) >= gt.get("tables", 2)
            and first is not None
            and first["cols"] >= 8
            and first["rows"] >= 20
            and second is not None
            and second["cols"] >= 8
            and second["rows"] >= 3
            and land_ok
        )
        return {
            "check": "两页横排表都转正 + 两张表都重建 + 都进横版页面（页面横放）",
            "rotated_pages": stats.get("rotated_pages"),
            "landscape_pages": stats.get("landscape_pages"),
            "rebuilt": rebuilt,
            "tables_in_docx": len(tables),
            "section_orients": orients,
            "table_sections": table_secs,
            "first_table": first,
            "second_table": second,
            "value": (
                f"转正 {stats.get('rotated_pages')} 页；重建 {rebuilt} 张；docx 里 {len(tables)} 张表；"
                f"首表 {first['rows'] if first else 0}行×{first['cols'] if first else 0}列；"
                f"次表 {second['rows'] if second else 0}行×{second['cols'] if second else 0}列；"
                f"节方向 {orients} 表在节 {table_secs}（1=横版）"
            ),
            "passed": ok,
        }

    if sid.endswith("sideways"):
        gt = info.get("ground_truth", {})
        # 横版表格侧躺在竖版纸上：转正后重建，且整页输出为横版页面。
        orients, table_secs = _section_layout(docx_path)
        ok = (
            (stats.get("rotated_pages") or 0) >= gt.get("rotated_pages", 1)
            and (stats.get("landscape_pages") or 0) >= gt.get("landscape_pages", 1)
            and rebuilt >= 1
            and first is not None
            and first["cols"] == gt.get("columns")
            and first["rows"] == gt.get("rows")
            and orients == [1]
            and table_secs == [0]
        )
        return {
            "check": "转正后重建 8 列 × 13 行表格，且整页是横版页面（页面横放）",
            "rotated_pages": stats.get("rotated_pages"),
            "landscape_pages": stats.get("landscape_pages"),
            "rebuilt": rebuilt,
            "first_table": first,
            "section_orients": orients,
            "table_sections": table_secs,
            "value": (
                f"转正 {stats.get('rotated_pages')} 页；重建 {rebuilt} 张；"
                f"首表 {first['rows'] if first else 0}行×{first['cols'] if first else 0}列；"
                f"节方向 {orients} 表在节 {table_secs}（1=横版）"
            ),
            "passed": ok,
        }

    if sid.endswith("skewed"):
        # 二期改为倾角校正：2° 歪页转正后必须重建出正确的表（8 列），
        # 且提示语要说"已自动转正"，不许沉默。判据写"用户看到的结果"，
        # 不是"程序现在的输出" —— 老判据（必须 0 张）已随口径变更作废。
        ok = rebuilt >= 1 and first is not None and first.get("cols") == 8 and "转正" in hints
        return {
            "check": "2° 歪页自动转正后重建 8 列表格，并提示已转正",
            "rebuilt": rebuilt,
            "failed": failed,
            "first_table": first,
            "value": (
                f"转正 {stats.get('deskewed_pages')} 页；重建 {rebuilt} 张；"
                f"首表 {first['rows'] if first else 0}行×{first['cols'] if first else 0}列；"
                f"提示含『转正』={'是' if '转正' in hints else '否'}"
            ),
            "passed": ok,
        }

    # borderless：一期不做，必须不硬凑。
    # 无框页面没有线，我们**看不出**这里是表，因此不会报"疑似表格未能重建"，
    # 只会给通用提示"扫描件表格不会重建" —— 这两种提示都算合规。
    told = ("未能重建" in hints) or ("不会重建" in hints)
    ok = rebuilt == 0 and not doc.tables and told
    return {
        "check": "无框表格不硬凑，且提示未重建",
        "rebuilt": rebuilt,
        "value": f"重建 {rebuilt} 张、文档里表格数 {len(doc.tables)}；已告知未重建={'是' if told else '否'}",
        "passed": ok,
    }


def check_encrypted(path: str, password: str) -> dict:
    """不给密码 -> encrypted；给错 -> wrong_password；给对 -> 能转。"""
    from pdf2word.infra.errors import EncryptedPdfError, WrongPasswordError

    steps = {}
    try:
        probe(path)
        steps["no_password"] = "opened"
    except EncryptedPdfError as exc:
        steps["no_password"] = exc.code
    except Pdf2WordError as exc:
        steps["no_password"] = exc.code

    try:
        probe(path, password="错误密码")
        steps["wrong_password"] = "opened"
    except WrongPasswordError as exc:
        steps["wrong_password"] = exc.code
    except Pdf2WordError as exc:
        steps["wrong_password"] = exc.code

    try:
        info = probe(path, password=password)
        steps["right_password"] = f"opened:{info.pages}p"
    except Pdf2WordError as exc:
        steps["right_password"] = exc.code

    return {
        "check": "加密件的三档提示",
        "steps": steps,
        "value": f"无密码={steps['no_password']} 错密码={steps['wrong_password']} 对密码={steps['right_password']}",
        "passed": steps["no_password"] == "encrypted"
        and steps["wrong_password"] == "wrong_password"
        and steps["right_password"].startswith("opened"),
    }


def run_one(info: dict, keep: bool = True) -> dict:
    path = _resolve(info["file"])
    item = {
        "id": info["id"],
        "category": info["category"],
        "file": info["file"],
        "origin": info.get("origin"),
        "exists": os.path.exists(path),
    }
    if not item["exists"]:
        item.update({"status": "missing", "value": "文件不存在，跳过", "passed": None})
        return item

    expected_error = info.get("expected_error")
    expected_any = info.get("expected_any") or []
    tt0 = time.time()

    # 1) 预检：超限/损坏/加密 在这类样本里是要"被拦下"才算对
    try:
        pinfo = probe(path, password=info.get("password"))
        pre = {"pages": pinfo.pages, "encrypted": pinfo.encrypted}
    except Pdf2WordError as exc:
        pre = {"error": exc.code, "message": exc.message}
    item["probe"] = pre

    if expected_error:
        ok = pre.get("error") == expected_error
        item.update(
            {
                "status": "probed",
                "value": f"预检 {time.time() - tt0:.2f}s -> {pre.get('error') or 'opened'}（期望 {expected_error}）",
                "passed": ok,
            }
        )
        return item

    if expected_any and pre.get("error"):
        ok = pre["error"] in expected_any
        item.update(
            {
                "status": "probed",
                "value": f"预检 -> {pre['error']}（允许 {expected_any}）",
                "passed": ok,
            }
        )
        return item

    if pre.get("error"):
        # 预检就挂了，但样本本应可转：算失败
        item.update({"status": "probe_error", "value": f"预检失败：{pre.get('error')}", "passed": False})
        return item

    # 2) 转换
    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, os.path.splitext(os.path.basename(path))[0] + ".docx")
    try:
        reset_reservations()
        t0 = time.time()
        stats = convert(path, out, password=info.get("password"))
        item["seconds"] = round(time.time() - t0, 2)
        item["stats"] = {
            k: stats.get(k)
            for k in (
                "pages", "text_pages", "scanned_pages", "paragraphs", "tables",
                "chars", "ocr_avg", "rotated_pages", "landscape_pages",
            )
        }
    except Pdf2WordError as exc:
        item.update({"status": "convert_error", "value": f"转换失败：{exc.code}", "passed": False})
        return item

    docx_path = stats.get("output", out)
    item["docx"] = os.path.relpath(docx_path, ROOT)

    # 3) 分类断言
    cid = info["id"]
    if info.get("password"):
        res = check_encrypted(path, info["password"])
    elif "scan_table" in cid:
        res = check_scan_table(docx_path, stats, info)
    elif cid.startswith("cross_page"):
        res = check_cross_page_table(docx_path, info)
    elif cid == "two_column":
        res = check_two_column(docx_path, info)
    elif cid == "with_images":
        res = check_with_images(docx_path, info)
    elif cid == "mixed_text_table":
        res = check_mixed_text_table(docx_path, info)
    elif expected_any and "ok" in expected_any:
        # 目录错乱的损坏件被容错解析后正常转换 —— 属于允许的结局
        res = {
            "check": "损坏件被容错解析后正常转换",
            "value": f"预检未报错，转换成功 {item['stats'].get('pages')} 页",
            "passed": True,
        }
    else:
        res = {
            "check": "自动指标（真实排版需人工核对）",
            "value": f"{item['stats'].get('pages')} 页 / {item['stats'].get('paragraphs')} 段 / "
                     f"{item['stats'].get('tables')} 表 / {item['seconds']}s",
            "passed": None,
            "needs_manual": True,
        }

    item.update(res)
    item["status"] = "checked"
    if not keep and os.path.exists(docx_path):
        os.remove(docx_path)
    return item


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="跑样本验收")
    ap.add_argument("--only", default="", help="只跑 id 或类别里含该子串的样本")
    ap.add_argument("--keep-docx", action="store_true", help="保留转出的 docx（默认就保留）")
    args = ap.parse_args(argv)

    with open(MANIFEST, encoding="utf-8") as f:
        samples = json.load(f)["samples"]

    if args.only:
        samples = [s for s in samples if args.only in s["id"] or args.only in s["category"]]

    # 先清上一次的产出：同名输出会被"绝不覆盖"规则加上 (1)(2) 后缀，
    # 不清的话第二次跑出来的是新文件，人眼打开的可能还是旧的（踩过）。
    if os.path.isdir(OUT_DIR):
        for name in os.listdir(OUT_DIR):
            if name.lower().endswith((".docx", ".pdf")):
                try:
                    os.remove(os.path.join(OUT_DIR, name))
                except OSError:
                    pass

    results = [run_one(s) for s in samples]

    report = {
        "generated_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "total": len(results),
        "passed": sum(1 for r in results if r.get("passed") is True),
        "failed": sum(1 for r in results if r.get("passed") is False),
        "needs_manual": sum(1 for r in results if r.get("passed") is None),
        "results": results,
    }
    with open(os.path.join(ROOT, "samples", "acceptance_report.json"), "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)

    for r in results:
        mark = {True: "通过", False: "不通过", None: "待人工"}.get(r.get("passed"), "?")
        print(f"[{mark}] {r['category']:<6} {r['id']:<26} {r.get('value', '')}")

    print()
    print(f"共 {report['total']} 个：通过 {report['passed']}，不通过 {report['failed']}，待人工 {report['needs_manual']}")
    print("报告：samples/acceptance_report.json")
    return 0 if report["failed"] == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
