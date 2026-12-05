# -*- coding: utf-8 -*-
"""
扫描件页面解析：渲染成位图 -> RapidOCR 识别 -> 聚行 -> 段落合并 -> 写出。

OCR 引擎用进程内单例，避免每个文件重新加载模型（模型加载约 1 秒级）。
算法与原型 converter.py 一致；新增"翻拍件可能性"启发式评估，供提示语分档使用。
"""

from __future__ import annotations

import threading
from typing import Optional

import numpy as np

from .docx_writer import write_paragraph, write_table
from .layout import merge_lines
from .scan_table import count_lines, rebuild_table
from .textpage import guess_align

# 渲染倍率：2.0 在实测中兼顾识别率与速度（扫描件约 1.5 秒/页）
RENDER_SCALE = 2.0

# OCR 行聚类的纵向容差（像素，2 倍渲染下）
OCR_LINE_TOL = 14

# OCR 结果统一字号，避免行高抖动触发 size_changed 误判
OCR_FONT_SIZE = 10.5

# 旋转页判定：竖线明显多于横线，说明表格是横排放进竖版扫描页的
# （实测一份旋转扫描的公文第 5 页：12 横 / 24 竖；正常页是 2 横 / 0 竖）
ROTATE_MIN_LINES = 6
ROTATE_DOMINANCE = 1.5

_ocr = None
# RapidOCR 单例在多线程下并发调用缺乏官方线程安全保证，
# 这里用锁把 OCR 推理串行化；文字版页面仍可并行处理。
_ocr_lock = threading.Lock()


def get_ocr():
    """获取（或初始化）RapidOCR 单例。"""
    global _ocr
    if _ocr is None:
        with _ocr_lock:
            if _ocr is None:
                from rapidocr_onnxruntime import RapidOCR

                _ocr = RapidOCR()
    return _ocr


def reset_ocr() -> None:
    """释放 OCR 单例（测试或退出前调用）。"""
    global _ocr
    _ocr = None


def render_page(pdf_doc, page_idx: int, scale: float = RENDER_SCALE):
    """把 pdfium 页面渲染成 PIL 图像。"""
    return pdf_doc[page_idx].render(scale=scale).to_pil()


def estimate_photo_likelihood(pil) -> float:
    """
    估计一页是"打印后扫描"还是"手机拍照/翻拍"。

    启发式，依据两个可解释的特征：
      1. 光照不均匀度 —— 拍照件有阴影和渐变，纯扫描件背景亮度均匀；
      2. 纸面占比 —— 扫描件背景是大片纯白，拍照件背景偏灰且带底噪。

    返回 0~1，越大越像拍照件。

    注意：这是未经标定的经验指标，只用于给用户分级提示，
    不能作为"是否需要人工校对"的唯一依据。
    """
    try:
        small = pil.convert("L").resize((160, 160))
        arr = np.asarray(small, dtype=np.float32)
    except Exception:
        return 0.0

    if arr.size == 0:
        return 0.0

    overall = float(arr.mean()) or 1.0

    # 1) 光照不均匀度：8x8 分块的块均值离散程度
    grid = arr.reshape(8, 20, 8, 20).mean(axis=(1, 3))
    uneven = float(grid.std()) / overall

    # 2) 纸面占比：接近纯白的像素比例
    white_ratio = float((arr > 200).mean())

    # 经验映射：扫描件 uneven 多在 0.05 以下，拍照件常在 0.12 以上
    s_uneven = min(max((uneven - 0.05) / 0.10, 0.0), 1.0)
    # 扫描件 white_ratio 常在 0.75 以上，拍照件明显偏低
    s_white = min(max((0.75 - white_ratio) / 0.35, 0.0), 1.0)

    return round(float(0.6 * s_uneven + 0.4 * s_white), 3)


def _write_paragraphs(items, doc, stats: dict, img_w: int) -> None:
    """把一批 OCR 文本块聚行、合并成段落并写出（表格外的文字走这里）。"""
    if not items:
        return

    items = sorted(items, key=lambda d: (d["top"], d["x0"]))
    lines = []
    for it in items:
        placed = False
        for ln in lines:
            if abs(ln[0]["top"] - it["top"]) <= OCR_LINE_TOL:
                ln.append(it)
                placed = True
                break
        if not placed:
            lines.append([it])
    for ln in lines:
        ln.sort(key=lambda d: d["x0"])

    line_objs = []
    for ln in lines:
        txt = "".join(d["text"] for d in ln).strip()
        if not txt:
            continue
        line_objs.append(
            {
                "text": txt,
                "x0": min(d["x0"] for d in ln),
                "x1": max(d["x1"] for d in ln),
                "top": min(d["top"] for d in ln),
                "bottom": max(d["bottom"] for d in ln),
                # OCR 行高波动大，统一字号避免 size_changed 误判
                "size": OCR_FONT_SIZE,
                "bold": False,
                "align": guess_align(
                    min(d["x0"] for d in ln), max(d["x1"] for d in ln), img_w
                ),
                "color": None,
                "score": sum(d["score"] for d in ln) / len(ln),
            }
        )

    paras, debug = merge_lines(line_objs, img_w, is_ocr=True)
    for d in debug:
        stats["merge_decisions"].append(d)

    for para in paras:
        scores = [l.get("score", 1.0) for l in para.get("lines", [])]
        if scores:
            avg = sum(scores) / len(scores)
            stats["ocr_scores"].append(avg)
            if avg < 0.5:
                stats["ocr_low_lines"] += 1
        para["size"] = OCR_FONT_SIZE
        write_paragraph(doc, para, stats, img_w)
        stats["ocr_lines"] += para.get("line_count", 1)


def _ocr_items(pil):
    """跑一次 OCR，返回统一的文本块列表。"""
    img = np.array(pil)[:, :, ::-1]
    # 必须先取到实例再加锁：get_ocr() 内部也要拿同一把非重入锁，
    # 在锁里调用它会自死锁（2026-12-05 实测：进程卡住直到被超时杀掉）。
    ocr = get_ocr()
    with _ocr_lock:
        result, _ = ocr(img)
    items = []
    for box, text, score in result or []:
        ys = [p[1] for p in box]
        xs = [p[0] for p in box]
        items.append(
            {
                "text": text,
                "score": float(score),
                "x0": min(xs),
                "x1": max(xs),
                "top": min(ys),
                "bottom": max(ys),
            }
        )
    return items


def _probe_angle(pil) -> int:
    """
    用两张小裁剪比较 -90 / +90 哪个方向"读得出字"，决定怎么转正。

    为什么不直接整页试两次：整页 OCR 一次 2 秒，两次就翻倍；
    而且转反时检测模型会把躺倒的字切成大量碎框，又慢又费内存。
    裁剪只要 0.1~0.8 秒，足够分辨方向。
    """
    best = (0, -90)
    for angle in (-90, 90):
        rotated = pil.rotate(angle, expand=True)
        w, h = rotated.size
        boxes = [
            (0.20, 0.15, 0.62, 0.42),  # 上部（标题、表头）
            (0.20, 0.50, 0.62, 0.82),  # 中下部（数据行）
        ]
        chars = 0
        for x0, y0, x1, y1 in boxes:
            crop = rotated.crop((int(w * x0), int(h * y0), int(w * x1), int(h * y1)))
            chars += sum(len(it["text"]) for it in _ocr_items(crop))
        if chars > best[0]:
            best = (chars, angle)
    return best[1]


def _orient(pil):
    """
    页面若是横排内容被竖着扫进来的，就转正再识别。

    判断依据：竖线明显多于横线（表格的行线转 90° 后变成竖线）。
    返回 (图像, 文本块, 旋转角度)。
    """
    h_lines, v_lines = count_lines(pil)
    if not (v_lines >= ROTATE_MIN_LINES and v_lines > ROTATE_DOMINANCE * max(h_lines, 1)):
        return pil, _ocr_items(pil), 0

    angle = _probe_angle(pil)
    rotated = pil.rotate(angle, expand=True)
    items = _ocr_items(rotated)
    if not items:  # 转正后一个块都没读到，宁可回原图，也不能交白卷
        return pil, _ocr_items(pil), 0
    return rotated, items, angle


def read_scanned_page(pdf_doc, page_idx: int, stats: Optional[dict] = None):
    """
    渲染 + 转正 + OCR，返回 (图像, 文本块, 旋转角度)。

    抽成公开函数是因为「PDF 转 Excel」也要同一份结果：它只需要表格，
    但转正逻辑与 OCR 实例必须共用，否则两处各写一遍迟早走偏。
    传 stats 时顺手记下转正页数（转正意味着表格方向要人工核对）。
    """
    pil = render_page(pdf_doc, page_idx)
    pil, items, angle = _orient(pil)
    if angle and stats is not None:
        stats["rotated_pages"] = stats.get("rotated_pages", 0) + 1
    return pil, items, angle


def convert_scanned_page(pdf_doc, page_idx: int, doc, stats: dict) -> None:
    """OCR 并转换一页扫描件。"""
    pil, items, _angle = read_scanned_page(pdf_doc, page_idx, stats)
    # 翻拍特征在转正后的图上算，方向不影响结论
    stats["photo_scores"].append(estimate_photo_likelihood(pil))
    if not items:
        return

    img_w, _ = pil.size

    # 先试表格重建（一期只支持带框表格）。失败不报错，退回文字行输出，
    # 但把原因记下来，汇总时告诉用户"这页有表但没重建"。
    table = rebuild_table(pil, items)
    if table.ok:
        stats["scan_tables"] += 1
        stats["scan_table_cells"] += table.grid.rows * table.grid.cols
        top, bottom = table.grid.bbox[1], table.grid.bbox[3]
        _write_paragraphs([d for d in items if d["bottom"] < top - 2], doc, stats, img_w)
        write_table(doc, table.rows, stats)
        _write_paragraphs([d for d in items if d["top"] > bottom + 2], doc, stats, img_w)
        return

    if table.likely:
        key = table.reason.split("(")[0]
        stats["scan_table_failed"][key] = stats["scan_table_failed"].get(key, 0) + 1
    _write_paragraphs(items, doc, stats, img_w)
