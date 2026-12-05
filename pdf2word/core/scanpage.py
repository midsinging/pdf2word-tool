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

# 旋转页判定一（粗筛）：竖线明显多于横线，说明表格是横排放进竖版扫描页的
# （实测一份旋转扫描的公文第 5 页：12 横 / 24 竖；正常页是 2 横 / 0 竖）
ROTATE_MIN_LINES = 6
ROTATE_DOMINANCE = 1.5

# 旋转页判定二（主判据）：文本块的宽高比中位数。
# 横排的一行字远宽于高 —— 实测普通文字页 13~26、密集表格页 2.3~2.7；
# 被竖着扫进来时一行字变成一根竖条，整页只剩 0.05~0.47。
# 这条是为"列多行少的横排表格"补的：它转 90° 后竖线并不占绝对多数
# （实测某份明细表 21 横 / 9 竖），靠行数判据会漏（2026-12-05 实测漏掉第 6 页）。
SIDEWAYS_AR = 1.2       # 低于它才怀疑"躺倒"
UPRIGHT_AR = 2.0        # 转正后必须达到这个宽高比，才算转正成功
SIDEWAYS_MIN_BLOCKS = 4  # 块太少时宽高比没有统计意义，退回行数判据
FLIP_RATIO_LIMIT = 0.5   # 行方向分类器判为 180° 的比例超过它，说明整页是倒的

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

    注：RapidOCR 带行方向分类器，会把每行 180° 的翻转纠回来，所以 ±90 两个方向
    "读出的字数"往往几乎相等（实测 186 vs 184）。**它分不出正倒**，只能作为
    分类器不可用时的退路；正常路径见 _flip_ratio()。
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


def _median_aspect(items) -> float:
    """
    文本块"宽 / 高"的中位数。

    横排文本 >> 1，躺倒后 << 1，是最直接的"字往哪边排"的量度。
    单字块（一个汉字近乎正方形）也能用：整页取中位数，不会被个别块带偏。
    """
    vals = []
    for it in items:
        w = it["x1"] - it["x0"]
        h = it["bottom"] - it["top"]
        if h > 0 and w > 0:
            vals.append(w / h)
    if not vals:
        return 0.0
    return float(np.median(vals))


def _flip_ratio(pil, items, limit: int = 20):
    """
    用 OCR 自带的文本行方向分类器，估计"这一帧里有多少行是倒着的"。

    分类器只认 0° / 180°，但足够区分 ±90：转对方向时整页是正的（比例≈0），
    转反方向时整页倒过来（比例≈1）。实测某份公文第 5 页：-90 为 0.00、+90 为 0.95；
    第 6 页：-90 为 0.00、+90 为 1.00。

    取不到结果（分类器不可用 / 没有可用裁剪）返回 None，由调用方退回旧逻辑。
    """
    try:
        ocr = get_ocr()
        arr = np.array(pil)
        crops = []
        for it in sorted(items, key=lambda d: -len(d["text"]))[:limit]:
            if len(it["text"]) < 2:
                continue
            x0 = max(int(it["x0"]) - 2, 0)
            x1 = int(it["x1"]) + 2
            y0 = max(int(it["top"]) - 2, 0)
            y1 = int(it["bottom"]) + 2
            crop = arr[y0:y1, x0:x1]
            if crop.size and crop.shape[0] >= 8:
                crops.append(crop[:, :, ::-1])
        if not crops:
            return None
        with _ocr_lock:  # 分类器与识别器共用一个 onnx 会话，串行化
            _, cls_res, _ = ocr.text_cls(crops)
        labels = [str(r[0]) for r in cls_res]
        if not labels:
            return None
        return sum(1 for lb in labels if "180" in lb) / len(labels)
    except Exception:
        return None


def _rotate_items_180(size, items):
    """
    把文本块坐标整体转 180°。

    分类器已经把每行倒着的文字纠回正序再识别，所以文字不用动，只翻坐标
    —— 换来的好处是不必再跑一遍整页 OCR。
    """
    w, h = size
    out = []
    for it in items:
        out.append(
            {
                **it,
                "x0": w - it["x1"],
                "x1": w - it["x0"],
                "top": h - it["bottom"],
                "bottom": h - it["top"],
            }
        )
    return out


def _looks_sideways_by_lines(pil) -> bool:
    """旧判据：竖线明显多于横线。作为宽高比判据的兜底（块太少时用）。"""
    h_lines, v_lines = count_lines(pil)
    return v_lines >= ROTATE_MIN_LINES and v_lines > ROTATE_DOMINANCE * max(h_lines, 1)


def _orient(pil):
    """
    页面若是横排内容被竖着扫进来的，就转正再识别。

    两步判据，任一命中就当"疑似躺倒"，但转完必须真的更像横排才采用：
      1. 文本块宽高比中位数 < SIDEWAYS_AR —— 主判据，列多行少的表格靠它才认得出；
      2. 竖线明显多于横线 —— 兜底，块太少、宽高比没有统计意义时用。

    方向用 OCR 行方向分类器定（转反会让表格整页倒置、行序列序全反）。
    返回 (图像, 文本块, 旋转角度)。
    """
    items = _ocr_items(pil)

    aspect = _median_aspect(items) if len(items) >= SIDEWAYS_MIN_BLOCKS else None
    suspect = aspect is not None and aspect < SIDEWAYS_AR
    if not suspect:
        # 宽高比不像躺倒，再用行数兜一层；这层要算形态学，别白跑
        suspect = _looks_sideways_by_lines(pil)
    if not suspect:
        return pil, items, 0

    # 先按 -90 转一次。转完宽高比必须明显变大，否则说明本来就该竖着 ——
    # 宁可少转（原样交给 OCR，最差是读得难看），也不能把正常页转倒。
    rotated = pil.rotate(-90, expand=True)
    items_r = _ocr_items(rotated)
    if not items_r:
        return pil, items, 0
    aspect_r = _median_aspect(items_r)
    if aspect_r < UPRIGHT_AR or (aspect is not None and aspect_r < aspect * 2):
        return pil, items, 0

    # 方向：分类器说整页倒着，就再翻 180°（净旋转 +90）
    flip = _flip_ratio(rotated, items_r)
    if flip is None:
        angle = _probe_angle(pil)  # 分类器不可用时的退路
        if angle == -90:
            return rotated, items_r, -90
        rotated = pil.rotate(angle, expand=True)
        items_r = _ocr_items(rotated)
        if not items_r:
            return pil, items, 0
        return rotated, items_r, angle

    if flip > FLIP_RATIO_LIMIT:
        upright = rotated.rotate(180, expand=True)
        return upright, _rotate_items_180(upright.size, items_r), 90
    return rotated, items_r, -90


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
