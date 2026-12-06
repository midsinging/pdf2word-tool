# -*- coding: utf-8 -*-
"""
文字版 PDF 页面解析。

流程：识别表格（多策略 + 真表格校验）-> 表格修正并写出
      -> 表格外文字聚行 -> 段落合并 -> 写出段落。
算法与原型 converter.py 一致，行为未改动。
"""

from __future__ import annotations

from docx.shared import RGBColor

from .docx_writer import write_image, write_paragraph, write_table, write_table_title
from .images import page_images
from .layout import find_tables_robust, fix_table, merge_lines

# 判定为扫描页的字符数阈值
SCANNED_CHAR_THRESHOLD = 30


def is_scanned_page(page, threshold: int = SCANNED_CHAR_THRESHOLD) -> bool:
    """字符极少且含图片 -> 认为是扫描件页面。"""
    return len(page.chars) < threshold and len(page.images) > 0


def cluster_lines(words, y_tol: float = 3):
    """按 top 坐标把词聚成行。"""
    if not words:
        return []
    words = sorted(words, key=lambda w: (round(w["top"], 1), w["x0"]))
    lines, cur, cur_top = [], [words[0]], words[0]["top"]
    for w in words[1:]:
        if abs(w["top"] - cur_top) <= y_tol:
            cur.append(w)
        else:
            lines.append(cur)
            cur, cur_top = [w], w["top"]
    lines.append(cur)
    for ln in lines:
        ln.sort(key=lambda w: w["x0"])
    return lines


# ---------------------------------------------------------------- 双栏识别
#
# 为什么需要：双栏 PDF 的阅读顺序是"左栏读完再读右栏"，而 cluster_lines 按
# 视觉行（同一水平线）聚词，天然会把左右两栏同一高度的两行拼成一段 ——
# 实测 48 段里出现 20 处跨栏逆序（见 samples/双栏_合成.pdf）。
# 这里不改全局行为，只在"确实像双栏"的页面上换顺序：

COL_TOL = 6.0


def detect_columns(words, page_width: float, page_height: float):
    """
    判断这一页是不是两栏。是则返回栏位信息，否则返回 None。

    注意判在**词**这一层，不能判在行这一层：cluster_lines 是按水平线聚词的，
    双栏页面上左右两栏同一高度的词会被聚成"一行"，那时再判就永远判不出来。

    判据（都要满足）：
      - 左右两侧各 ≥10 个词、每侧横向跨度不窄于页面 18%；
      - 跨栏词（标题等横跨两栏的）不超过 20%；
      - 两侧都从页面上部延伸到下部（竖向覆盖 ≥ 页面高度 45%）。
    """
    if len(words) < 20:
        return None

    split = page_width / 2.0
    left, right, spanning = split_words_by_column(words, split)

    if len(left) < 10 or len(right) < 10:
        return None
    if len(spanning) > len(words) * 0.20:
        return None

    left_x0, left_x1 = min(w["x0"] for w in left), max(w["x1"] for w in left)
    right_x0, right_x1 = min(w["x0"] for w in right), max(w["x1"] for w in right)
    if (left_x1 - left_x0) < page_width * 0.18 or (right_x1 - right_x0) < page_width * 0.18:
        return None

    for group in (left, right):
        top = min(w["top"] for w in group)
        bottom = max(w["bottom"] for w in group)
        if bottom - top < page_height * 0.45:
            return None

    return {
        "split": split,
        "left": (left_x0, left_x1),
        "right": (right_x0, right_x1),
        "left_count": len(left),
        "right_count": len(right),
        "spanning_count": len(spanning),
    }


def split_words_by_column(words, split: float, tol: float = COL_TOL):
    """把词分成 (左栏, 右栏, 跨栏) 三组。"""
    left, right, spanning = [], [], []
    for w in words:
        if w["x1"] <= split + tol:
            left.append(w)
        elif w["x0"] >= split - tol:
            right.append(w)
        else:
            spanning.append(w)
    return left, right, spanning


def _merge_column(group, x_from: float, x_to: float, page_width: float):
    """
    在同一栏的坐标系里做段落合并。

    合并判据里"上一行是否写到右边距"用的是相对页面宽度的比例，
    必须换成"栏宽"才有意义，否则左栏每行都会被判成"没写满"→ 行行断段。
    """
    if not group:
        return [], []
    width = max(x_to - x_from, 1.0)
    shifted = []
    for l in group:
        s = dict(l)
        s["x0"] = l["x0"] - x_from
        s["x1"] = l["x1"] - x_from
        s["align"] = guess_align(s["x0"], s["x1"], width)
        shifted.append(s)
    paras, debug = merge_lines(shifted, width)
    for p in paras:
        p["x0"] += x_from
        p["x1"] += x_from
    return paras, debug


def lines_from_clusters(raw_lines, page_width: float):
    """把 cluster_lines 的结果整理成行字典（文本、坐标、字号、加粗、对齐、颜色）。"""
    lines = []
    for ln in raw_lines:
        txt = "".join(w["text"] for w in ln).strip()
        if not txt:
            continue
        sizes = [w.get("size", 10.5) for w in ln if w.get("size")]
        size = max(sizes) if sizes else 10.5
        fonts = [w.get("fontname", "") or "" for w in ln]
        bold = any("bold" in f.lower() or "heavy" in f.lower() for f in fonts)
        x0 = min(w["x0"] for w in ln)
        x1 = max(w["x1"] for w in ln)
        lines.append(
            {
                "text": txt,
                "x0": x0,
                "x1": x1,
                "top": min(w["top"] for w in ln),
                "bottom": max(w["bottom"] for w in ln),
                "size": size,
                "bold": bold,
                "align": guess_align(x0, x1, page_width),
                "color": color_of(ln),
            }
        )
    return lines


def merge_two_column_lines(left_lines, right_lines, full_lines, cols, page_width: float):
    """
    双栏页面按"带（band）"输出阅读顺序。

    跨栏行（标题、通栏说明）把页面横切成若干带；每一带里先输出该带内的
    跨栏行，再左栏自上而下、最后右栏自上而下 —— 这正是人读双栏的顺序。

    返回 (段落列表, 合并决策列表)，与 merge_lines 一致。
    """
    left_bounds, right_bounds = cols["left"], cols["right"]
    seps = sorted(full_lines, key=lambda l: l["top"])

    def band_of(line) -> int:
        return sum(1 for s in seps if line["top"] < s["top"] - 1)

    paras, debug = [], []
    for b in range(len(seps) + 1):
        for sep in seps:
            if band_of(sep) == b:
                p, d = merge_lines([sep], page_width)
                paras.extend(p)
                debug.extend(d)
        band_left = [l for l in left_lines if band_of(l) == b]
        band_right = [l for l in right_lines if band_of(l) == b]
        if band_left:
            p, d = _merge_column(band_left, left_bounds[0], left_bounds[1], page_width)
            paras.extend(p)
            debug.extend(d)
        if band_right:
            p, d = _merge_column(band_right, right_bounds[0], right_bounds[1], page_width)
            paras.extend(p)
            debug.extend(d)
    return paras, debug


def guess_align(x0: float, x1: float, page_width: float) -> str:
    """按左右留白推断对齐方式。"""
    left_gap = x0
    right_gap = page_width - x1
    width = x1 - x0
    if width < page_width * 0.6:
        if abs(left_gap - right_gap) < page_width * 0.06:
            return "center"
        if left_gap > page_width * 0.18:
            return "right"
    return "left"


def color_of(line):
    """取行内第一个非浅色文字颜色。"""
    for w in line:
        c = w.get("non_stroking_color")
        if not c:
            continue
        try:
            if isinstance(c, (list, tuple)) and len(c) >= 3:
                r, g, b = c[0], c[1], c[2]
                if isinstance(r, float) and r <= 1.0:
                    r, g, b = int(r * 255), int(g * 255), int(b * 255)
                if not (r > 200 and g > 200 and b > 200):
                    return RGBColor(int(r), int(g), int(b))
        except Exception:
            pass
    return None


def text_page_items(page, stats: dict, mode: str = "layout", pdf_page=None) -> list:
    """
    一页文字版 PDF -> 有序内容流（段落 / 表标题 / 表格 / 图片），Word 与 Excel 共用。

    mode="text"（仅提取文字）：不找表，所有文字按阅读序出段落。适合排版极复杂、
    只要文字内容的件；表格会散成文字行，但不会有"认错的表"。

    pdf_page：传入 pypdf 的同一页才会取内嵌图（只有 Word 需要插图，
    Excel 侧不传，保持"内容流里没有图片项"）。

    顺序：单栏按 y 排（正文、表、表下说明天然交错）；双栏保持"先左栏后右栏"
    的阅读序，表格与图片按 y 插到段落之间 —— 双栏的段落 y 值是来回跳的，按 y 排会读乱。
    """
    pw = page.width

    # 1) 表格：多策略选最优 + 真表格校验（"仅提取文字"模式整段跳过）
    if mode == "text":
        tables, strategy, fill_rate, rejected = [], None, 0.0, []
    else:
        tables, strategy, fill_rate, rejected = find_tables_robust(page)
    if tables:
        stats["table_strategy"] = str(strategy)
        stats["table_fill_rate"] = round(fill_rate, 3)
    for r in rejected:
        stats["tables_rejected"][r] = stats["tables_rejected"].get(r, 0) + 1

    table_bboxes = [t.bbox for t in tables]

    def in_table(obj) -> bool:
        cx = (obj["x0"] + obj["x1"]) / 2
        cy = (obj["top"] + obj["bottom"]) / 2
        for bx0, btop, bx1, bbottom in table_bboxes:
            if bx0 - 2 <= cx <= bx1 + 2 and btop - 2 <= cy <= bbottom + 2:
                return True
        return False

    # 2) 表格修正，产出内容项（标题贴着表格）
    table_items = []
    for t in tables:
        try:
            raw = t.extract()
        except Exception:
            continue
        if not raw:
            continue
        result = fix_table(raw)
        for f in result["fixes"]:
            stats["table_fixes"].append(f)
        for title in result["titles"]:
            table_items.append({"kind": "title", "text": title, "y": t.bbox[1] - 1})
        for tbl in result["tables"]:
            table_items.append(
                {"kind": "table", "rows": tbl, "merges": None, "y": t.bbox[1]}
            )

    # 3) 表格外文字 -> 行 -> 段落合并
    words = [
        w
        for w in page.extract_words(
            keep_blank_chars=False,
            extra_attrs=["fontname", "size", "non_stroking_color"],
        )
        if not in_table(w)
    ]
    raw_lines = cluster_lines(words)
    lines = lines_from_clusters(raw_lines, pw)

    cols = detect_columns(words, pw, page.height)
    if cols:
        left_words, right_words, full_words = split_words_by_column(words, cols["split"])
        paras, debug = merge_two_column_lines(
            lines_from_clusters(cluster_lines(left_words), pw),
            lines_from_clusters(cluster_lines(right_words), pw),
            lines_from_clusters(cluster_lines(full_words), pw),
            cols,
            pw,
        )
        stats["two_column_pages"] += 1
    else:
        paras, debug = merge_lines(lines, pw)
    for d in debug:
        stats["merge_decisions"].append(d)

    para_items = [{"kind": "para", "para": p, "y": p["top"]} for p in paras]

    # 4) 内嵌图：只取文字版页面的 XObject，扫描件整页位图不走这条路（13.4）
    image_items = []
    if pdf_page is not None:
        for fig in page_images(page, pdf_page, table_bboxes, stats.setdefault("image_skip_reasons", {})):
            image_items.append(
                {
                    "kind": "image",
                    "data": fig["data"],
                    "w": fig["w"],
                    "h": fig["h"],
                    "x0": fig["x0"],
                    "x1": fig["x1"],
                    "y": fig["top"],
                }
            )

    if cols:
        # 双栏：段落顺序就是阅读顺序，不能重排；表与图按 y 插进去
        items = list(para_items)
        for extra in sorted(table_items + image_items, key=lambda d: d["y"]):
            pos = next((k for k, it in enumerate(items) if it["y"] > extra["y"]), len(items))
            items.insert(pos, extra)
        return items

    return sorted(para_items + table_items + image_items, key=lambda d: d["y"])


def convert_text_page(page, doc, stats: dict, mode: str = "layout", pdf_page=None) -> None:
    """转换一页文字版 PDF。pdf_page 传入时插图（Word 路径），不传则纯文字。"""
    pw = page.width
    for item in text_page_items(page, stats, mode, pdf_page=pdf_page):
        if item["kind"] == "para":
            write_paragraph(doc, item["para"], stats, pw)
        elif item["kind"] == "image":
            write_image(doc, item, stats, pw)
        elif item["kind"] == "title":
            write_table_title(doc, item["text"], stats)
        else:
            write_table(doc, item["rows"], stats, merges=item.get("merges"))
