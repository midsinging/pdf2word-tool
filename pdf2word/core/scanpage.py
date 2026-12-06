# -*- coding: utf-8 -*-
"""
扫描件页面解析：渲染成位图 -> RapidOCR 识别 -> 聚行 -> 段落合并 -> 写出。

OCR 引擎用进程内单例，避免每个文件重新加载模型（模型加载约 1 秒级）。
算法与原型 converter.py 一致；新增"翻拍件可能性"启发式评估，供提示语分档使用。
"""

from __future__ import annotations

import re
import threading
from typing import Optional

import cv2
import numpy as np
from PIL import Image

from .docx_writer import write_image, write_paragraph, write_table
from .layout import merge_lines
from .scan_images import _inside_ratio, find_scan_pictures
from .scan_table import count_lines, estimate_skew, find_grids, rebuild_table
from . import formpage, typography

# 渲染倍率：2.0 在实测中兼顾识别率与速度（扫描件约 1.5 秒/页）
RENDER_SCALE = 2.0

# 小字页自适应提分辨率（四期）：
# 2 倍渲染下行高中位数低于这个值，说明整页是小字（实测合同附件页 18~22px，
# 公文正文 30~34px），这页按 UPSCALE_SCALE 重渲染再 OCR。
# 实测收益有限但真实：合同 p27 271→291 字、p29 491→519 字（+3%~7%），
# 速度代价约 +50%/页，所以只对判定为小字的页启用。
DENSE_LINE_PX = 22.0
UPSCALE_SCALE = 3.0

# 行高聚行的纵向容差（像素，2 倍渲染下）
OCR_LINE_TOL = 14

# OCR 结果统一字号（仅在无法估行高时兜底；正常路径由 typography 按行高换算）
OCR_FONT_SIZE = 10.5

# 强弱框分档：RapidOCR 默认把 <0.5 的框丢掉，小字（序号、单字表头）就在这一档。
# ≥0.5 强框（正文与表格都用）；0.3~0.5 弱框只用来补格子，不进正文（防噪声）。
STRONG_SCORE = 0.5
WEAK_SCORE = 0.3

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

# 倾角校正（二期）：超过 1.5° 的歪页原本直接拒绝出表（实测 2° 会把两列并成一列）。
# 现在改成先把整页转正再找表：转的只是图像与文本块坐标，不重跑 OCR
# （OCR 对 2° 以内的歪斜本来就认得出来，歪的是形态学找线）。
DESKEW_MIN_DEG = 1.0   # 小于这个角度不值得转：转正用插值，换来的是糊字，而 1° 以内找表本来就不受影响
DESKEW_MAX_DEG = 8.0   # 再大就不是"歪"而是"转错方向"，交给 _orient 处理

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


def _paras_from_items(items, stats: dict, img_w: int, gray=None):
    """
    把一批 OCR 文本块聚行、合并成段落（表格外的文字走这里）。返回段落列表。

    版式（字号/加粗/字体/对齐）从 OCR 框里推断，见 core/typography：
      - 字号：行高中位数 ÷ (渲染倍率 × 汉字 em 框系数)；
      - 加粗/黑体：比正文大且不满宽的行，或汉字为主且墨密度高的行；
      - 对齐：以本页正文左右边界为基准，不看页面宽度。
    """
    if not items:
        return []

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

    left, right = typography.page_margins(items, img_w)
    width = max(right - left, 1.0)

    line_objs = []
    for ln in lines:
        txt = "".join(d["text"] for d in ln).strip()
        if not txt:
            continue
        heights = sorted(d["bottom"] - d["top"] for d in ln)
        h = heights[len(heights) // 2]
        x0 = min(d["x0"] for d in ln)
        x1 = max(d["x1"] for d in ln)
        line_objs.append(
            {
                "text": txt,
                "x0": x0,
                "x1": x1,
                "top": min(d["top"] for d in ln),
                "bottom": max(d["bottom"] for d in ln),
                "size": typography.pt_from_height(h, RENDER_SCALE),
                "h_px": h,
                "ink": typography.ink_ratio(gray, x0, x1, min(d["top"] for d in ln),
                                            max(d["bottom"] for d in ln)),
                "line_frac": (x1 - x0) / width,
                "align": typography.classify_align(
                    x0, x1, left, right,
                    big_line=typography.pt_from_height(h, RENDER_SCALE) >= 20.0,
                ),
                "color": None,
                "score": sum(d["score"] for d in ln) / len(ln),
            }
        )

    if not line_objs:
        return []

    # 字号向正文基准吸附。基准取**跨页滑动中位数**而不是本页中位数：
    # 单独按页算会让第 1 页正文 16.5、第 2 页 17.5，同一份文件里字号忽大忽小。
    heights = [l["h_px"] for l in line_objs if l["h_px"] > 0]
    page_body_h = float(sorted(heights)[len(heights) // 2]) if heights else 0.0
    page_body = typography.pt_from_height(page_body_h, RENDER_SCALE)
    seen = stats.setdefault("body_sizes", [])
    if seen:
        # 沿用上一页定的基准；只有整页字号明显换了体系（差 2pt 以上）才重新定标，
        # 否则每页各算各的，同一份文件正文会 16.5 / 17.0 / 17.5 三档乱跳。
        body = seen[-1]
        if abs(page_body - body) > 2.0:
            body = page_body
    else:
        body = page_body
    seen.append(round(body, 1))
    h_cap = page_body_h * typography.MAX_LINE_HEIGHT_RATIO if page_body_h else 0.0
    for l in line_objs:
        if h_cap and l["h_px"] > h_cap:
            l["h_px"] = h_cap
        l["size"] = typography.snap_by_height(l["h_px"], page_body_h, body, RENDER_SCALE)
        l["bold"] = typography.is_heavy(l["text"], l["ink"], l["size"], body, l["line_frac"])
        l["font"] = typography.face_for(l["bold"])
        if l["bold"]:
            stats["heavy_lines"] = stats.get("heavy_lines", 0) + 1

    # 表单页：答案行（下划线上那半句）并回标签行，否则一条条款被拆成"标签/答案"两段
    if formpage.is_form_page(line_objs):
        line_objs, joined = formpage.join_form_answers(line_objs, img_w)
        if joined:
            stats["form_lines_joined"] = stats.get("form_lines_joined", 0) + joined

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
        para["size"] = round(_median([l["size"] for l in para.get("lines", [])]) or OCR_FONT_SIZE, 1)
        para["bold"] = bool(para.get("lines")) and para["lines"][0].get("bold", False)
        para["font"] = typography.face_for(para["bold"])
        sizes = stats.setdefault("type_sizes", {})
        key = f"{para['size']:g}"
        sizes[key] = sizes.get(key, 0) + 1

    paras, dropped = typography.polish_paragraphs(paras)
    if dropped:
        stats["dedup_paragraphs"] = stats.get("dedup_paragraphs", 0) + dropped
    return paras


def _median(vals):
    vals = sorted(v for v in vals if v)
    if not vals:
        return None
    return vals[len(vals) // 2]


def _ocr_items(pil):
    """
    跑 OCR，返回统一的文本块列表。每个块带 "weak" 标记。

    为什么要弱框与复检：RapidOCR 会把识别置信度 <0.5 的框**静默丢弃**，
    而窄列里的小字（汇总表序号 1~9、明细表 1~7、单字表头「乡」）恰恰都在 0.3~0.5
    这一档（2026-12-05 实测：1→0.49、2→0.32、7→0.00、20→0.36）。
    做法：
      1. text_score=0 拿到全部框，不再让默认过滤把小字吃掉；
      2. 对空文本/低分的框做 rec 复检（裁剪 + 略留边，单独识别），
         实测能把 7→0.44、乡→0.50、2→0.50；
      3. 分强弱：≥0.5 为强（正文、表格都用），0.3~0.5 为弱（只补空格子，不进正文）。

    另外对**红章区域**单独去章再识别：公章压住的字（落款单位、日期）原样识别
    只能读出碎片（"2026."、"月19日"），把红/品红像素置白后能整句读对
    （"2026年10月19日" 0.89）。只在红像素连通域内做，红头（也是红字）不受影响。
    """
    arr = np.asarray(pil.convert("RGB"))
    img_bgr = arr[:, :, ::-1]
    ocr = get_ocr()
    with _ocr_lock:
        prev_score = ocr.text_score
        ocr.text_score = 0.0  # 全量取框，过滤放到本函数里做
        try:
            result, _ = ocr(img_bgr)
        finally:
            ocr.text_score = prev_score

    raw = []
    for box, text, score in result or []:
        ys = [p[1] for p in box]
        xs = [p[0] for p in box]
        raw.append(
            {
                "text": text,
                "score": float(score),
                "x0": min(xs),
                "x1": max(xs),
                "top": min(ys),
                "bottom": max(ys),
            }
        )

    raw = _rescan_weak_boxes(img_bgr, raw)
    for it in raw:
        it["text"] = _clean_edges(it["text"])
    items = [it for it in raw if it["score"] >= WEAK_SCORE and it["text"]]

    # 红章行带去章补识别（公章压住的字），结果覆盖同位置的旧块
    items = _override_items(items, _deseam_lines(arr, items, ocr))

    for it in items:
        it["weak"] = it["score"] < STRONG_SCORE
    return items


_JUNK_EDGE = re.compile(
    r"^[^0-9A-Za-z一-鿿、，。；：？！（）《》“”‘’%．\-—]+|"
    r"[^0-9A-Za-z一-鿿、，。；：？！（）《》“”‘’%．\-—]+$"
)


def _clean_edges(text: str) -> str:
    """
    去掉首尾的识别杂点（'#品'→'品'、'.邢台市'→'邢台市'、'UV'→''）。

    只清首尾、只清"既不是汉字也不是数字/字母"的字符，所以不会伤到
    '2026年10月19日' 这种带数字的正常内容。
    """
    prev = None
    while prev != text:
        prev = text
        text = _JUNK_EDGE.sub("", text).strip()
    return text


def _rescan_weak_boxes(img_bgr, raw):
    """对空文本/低分的框做 rec 复检（裁剪 + 留边），把识别分提上来。"""
    todo = [
        it
        for it in raw
        if (not it["text"].strip()) or it["score"] < STRONG_SCORE
    ]
    if not todo:
        return raw
    crops = []
    for it in todo:
        x0 = max(int(it["x0"]) - 2, 0)
        x1 = int(it["x1"]) + 2
        y0 = max(int(it["top"]) - 2, 0)
        y1 = int(it["bottom"]) + 2
        crop = img_bgr[y0:y1, x0:x1]
        if crop.size and crop.shape[0] >= 6:
            crops.append(crop)
        else:
            crops.append(None)
    live = [(i, c) for i, c in zip(todo, crops) if c is not None]
    if not live:
        return raw
    ocr = get_ocr()
    with _ocr_lock:
        batch, _, _ = ocr.text_cls([c for _, c in live])
        recs, _ = ocr.text_recognizer(batch)
    for (it, _), (text, score) in zip(live, recs):
        text, score = str(text).strip(), float(score)
        if text and (score >= it["score"] or len(text) > len(it["text"])):
            it["text"], it["score"] = text, score
    return raw


def _deseam(arr_rgb):
    """红/品红像素（公章、红头线）置白，黑字保留。"""
    a = arr_rgb.astype(np.int16)
    r, g, b = a[..., 0], a[..., 1], a[..., 2]
    red = (r - np.maximum(g, b) > 25) & (r > 90)
    out = arr_rgb.copy()
    out[red] = [255, 255, 255]
    return out, red


def _deseam_lines(arr_rgb, items, ocr):
    """
    对"被红章压住的文本行组"去章补识别，返回文本块。

    为什么按行组而不是红像素连通域：红圈弧线被黑字切断成好几块，连通域只盖住半行，
    识别出来是碎片（实测「茶环境象」）。为什么行要聚成组：**裁剪太小读不出整句** ——
    单行行带（317×103）只能读出「2026」「19 日」碎块，上下扩到 562×300 就整句读对
    （「邢台市生态环境保护委员会办公室」0.91、「2026年10月19日」0.91）。

    不整页去章：红头本身就是红字，整页去章会把红头抹掉。
    阈值 0.7：章上弧形刻字会被读成碎片（「花环境象」0.55），高阈值挡住。
    """
    cleaned, red = _deseam(arr_rgb)
    if not red.any() or not items:
        return []
    h, w = red.shape

    lines = []
    for it in sorted(items, key=lambda d: d["top"]):
        for ln in lines:
            if abs(ln[-1]["top"] - it["top"]) <= OCR_LINE_TOL:
                ln.append(it)
                break
        else:
            lines.append([it])

    hits = []  # 被红章压住的行
    for ln in lines:
        y0 = min(i["top"] for i in ln)
        y1 = max(i["bottom"] for i in ln)
        band = red[int(y0):int(y1), :]
        if band.size and float(band.mean()) >= 0.002:
            hits.append([y0, y1, ln])
    groups = []  # 相邻行并成组（间距 100px 内）
    for y0, y1, ln in hits:
        if groups and y0 - groups[-1][1] <= 100:
            groups[-1][1] = max(groups[-1][1], y1)
            groups[-1][2].extend(ln)
        else:
            groups.append([y0, y1, list(ln)])

    out = []
    for gy0, gy1, members in groups:
        y0i = max(int(gy0) - 80, 0)
        y1i = min(int(gy1) + 30, h)
        band = red[y0i:y1i, :]
        red_xs = np.where(band.any(axis=0))[0] if band.size else np.array([0])
        lx0 = min(min(i["x0"] for i in members), float(red_xs[0]))
        lx1 = max(max(i["x1"] for i in members), float(red_xs[-1]))
        x0 = max(int(lx0) - 40, 0)
        x1 = min(int(lx1) + 40, w)
        crop = cleaned[y0i:y1i, x0:x1]
        if crop.size == 0:
            continue
        with _ocr_lock:
            result, _ = ocr(crop[:, :, ::-1])
        for box, text, score in result or []:
            text, score = _clean_edges(str(text)), float(score)
            if not text or score < 0.7:
                continue
            ys = [p[1] for p in box]
            xs = [p[0] for p in box]
            out.append(
                {
                    "text": text,
                    "score": score,
                    "x0": x0 + min(xs),
                    "x1": x0 + max(xs),
                    "top": y0i + min(ys),
                    "bottom": y0i + max(ys),
                }
            )
    return out


def _override_items(base, extra):
    """
    把补识别出的块并进来：同位置一律以补识别结果为准。

    为什么不是"留字多的"：原样识别的块常常是带错字的残缺长串
    （「邢台市生态境保护委宽会办公室」13 字），补识别的是干净短句 ——
    比长度会把错的留下。补识别只发生在红章行带，可信度更高。
    """
    out = list(base)
    for it in sorted(extra, key=lambda d: -len(d["text"])):
        out = [cur for cur in out if _overlap_ratio(it, cur) <= 0.4]
        out.append(it)
    return out


def _overlap_ratio(a, b) -> float:
    ix = max(0.0, min(a["x1"], b["x1"]) - max(a["x0"], b["x0"]))
    iy = max(0.0, min(a["bottom"], b["bottom"]) - max(a["top"], b["top"]))
    inter = ix * iy
    area_a = max((a["x1"] - a["x0"]) * (a["bottom"] - a["top"]), 1.0)
    area_b = max((b["x1"] - b["x0"]) * (b["bottom"] - b["top"]), 1.0)
    return inter / min(area_a, area_b)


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


def deskew_page(pil, items, correction_deg: float):
    """
    按 correction_deg（cv2 逆时针为正）把整页转正，文本块坐标同步变换。

    为什么整页转、不是只转表格：表格上下的正文也要在同一坐标系里聚行，
    只转表会把 bbox 与正文错开，段落被切错。旋转矩阵同时作用于图像与框，
    两边天然一致，不会累积误差。

    转的是图像和框，不重跑 OCR：OCR 对 2° 以内的歪斜本来就认得出字，
    歪坏的是"形态学找横竖线"这一步。转正后字会略糊一点，但格子对得上更重要。
    """
    arr = np.asarray(pil.convert("RGB"))
    h, w = arr.shape[:2]
    matrix = cv2.getRotationMatrix2D((w / 2.0, h / 2.0), correction_deg, 1.0)
    cos, sin = abs(matrix[0, 0]), abs(matrix[0, 1])
    new_w = int(round(h * sin + w * cos))
    new_h = int(round(h * cos + w * sin))
    matrix[0, 2] += new_w / 2.0 - w / 2.0
    matrix[1, 2] += new_h / 2.0 - h / 2.0

    out = cv2.warpAffine(
        arr, matrix, (new_w, new_h),
        flags=cv2.INTER_CUBIC,
        borderMode=cv2.BORDER_CONSTANT, borderValue=(255, 255, 255),
    )

    moved = []
    for it in items:
        pts = np.array(
            [[it["x0"], it["top"]], [it["x1"], it["top"]],
             [it["x1"], it["bottom"]], [it["x0"], it["bottom"]]],
            dtype=float,
        )
        xy = np.hstack([pts, np.ones((4, 1))]) @ matrix.T
        d = dict(it)
        d["x0"], d["x1"] = float(xy[:, 0].min()), float(xy[:, 0].max())
        d["top"], d["bottom"] = float(xy[:, 1].min()), float(xy[:, 1].max())
        moved.append(d)
    return Image.fromarray(out), moved, correction_deg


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

    # 四期：小字页自适应提分辨率。整页行高都很小的（合同附件、密密麻麻的条款），
    # 2 倍渲染下 OCR 会成片漏字，这一页按 3 倍重渲染重 OCR，再把图与框一起缩回
    # 2 倍坐标系 —— 下游（找表、插图、写出）都按 RENDER_SCALE 换算，不必跟着改。
    pil, items = _maybe_upscale(pdf_doc, page_idx, pil, items, angle, stats)

    # 二期：歪页不再一拒了之。0.5°~8° 先转正，再交给找表逻辑。
    # 小于 0.5° 不转（插值糊字，得不偿失）；大于 8° 多半是方向错，已由 _orient 兜住。
    if items:
        skew = estimate_skew(np.asarray(pil.convert("L")))
        if DESKEW_MIN_DEG <= abs(skew) <= DESKEW_MAX_DEG:
            pil, items, _correction = deskew_page(pil, items, skew)
            if stats is not None:
                stats["deskewed_pages"] = stats.get("deskewed_pages", 0) + 1
                stats["deskew_angles"] = list(stats.get("deskew_angles") or []) + [round(skew, 1)]
    return pil, items, angle


def _lines_median_height(items) -> float:
    """整页行高的中位数（像素，2 倍渲染口径）。"""
    hs = sorted(
        it["bottom"] - it["top"] for it in items if len(it["text"].strip()) >= 4
    )
    if len(hs) < 6:
        return 0.0
    return float(hs[len(hs) // 2])


def _rentate(pil, angle: int):
    """按 _orient 给出的净旋转角把图转回去，用于"重渲染后重新对齐方向"。"""
    if angle == 0:
        return pil
    return pil.rotate(angle, expand=True)


def _maybe_upscale(pdf_doc, page_idx, pil, items, angle, stats):
    """
    小字页按 UPSCALE_SCALE 重渲染重 OCR，再把结果缩回 2 倍坐标系。

    为什么缩小回来而不是全链路改倍率：插图判据（印章直径 240~420px、填满率）、
    找表阈值都是按 2 倍渲染标定的，改倍率等于把这些阈值全调一遍；
    缩回 2 倍时文字质量仍比直接 2 倍渲染好（OCR 是在 3 倍图上跑的）。
    """
    if stats is None or not items:
        return pil, items
    if _lines_median_height(items) >= DENSE_LINE_PX:
        return pil, items

    hi = render_page(pdf_doc, page_idx, scale=UPSCALE_SCALE)
    hi = _rentate(hi, angle)
    hi_items = _ocr_items(hi)
    if not hi_items or _lines_median_height(hi_items) < DENSE_LINE_PX:
        return pil, items

    k = RENDER_SCALE / UPSCALE_SCALE
    w = int(round(hi.size[0] * k))
    h = int(round(hi.size[1] * k))
    scaled = hi.convert("RGB").resize((w, h), Image.LANCZOS)
    scaled_items = []
    for it in hi_items:
        d = dict(it)
        for key in ("x0", "x1", "top", "bottom"):
            d[key] = float(d[key]) * k
        scaled_items.append(d)

    stats["upscaled_pages"] = stats.get("upscaled_pages", 0) + 1
    return scaled, scaled_items


def _cell_ocr(crop_pil) -> str:
    """
    单格补识别：小裁剪放大 3 倍再识别，专治整页检测漏掉的小字/淡字。

    实测某明细表的序号「1」只有 43 个墨点：整页检测连框都不给，
    裁出来 1 倍识别 0.27、放大 3 倍 0.47 —— 所以小裁剪一律先放大。
    大裁剪（合并区）不放大：大图上下文多，整块识别更准。
    接受线 0.3，读不出就留空，不硬凑。
    """
    img = np.asarray(crop_pil.convert("RGB"))
    if img.size == 0 or min(img.shape[:2]) < 8:
        return ""
    if min(img.shape[:2]) < 80:
        img = cv2.resize(img, None, fx=3, fy=3, interpolation=cv2.INTER_CUBIC)
    ocr = get_ocr()
    with _ocr_lock:
        prev = ocr.text_score
        ocr.text_score = 0.0
        try:
            result, _ = ocr(img[:, :, ::-1])
        finally:
            ocr.text_score = prev
    parts = []
    for box, text, score in result or []:
        text = _clean_edges(str(text))
        if text and float(score) >= 0.3:
            parts.append((min(p[1] for p in box), min(p[0] for p in box), text))
    parts.sort()
    return "".join(p[2] for p in parts)


MAX_SCAN_TABLES = 3  # 一页最多重建几张表（二期）：公文一页极少超过 3 张，多了必是误检


def scan_page_items(pil, items, stats: dict, mode: str = "layout", with_images: bool = True) -> list:
    """
    一页扫描件 -> 有序内容流（段落 / 表格 / 图片），Word 与 Excel 共用。

    顺序：表格上方的段落 -> 表 -> 表后段落 -> 下一张表 …（二期支持一页多表）。
    弱框（小字）只进表格，不进正文 —— 正文宁缺毋滥。

    做法：每找到一张表就把该区域涂白再找下一张，最多 MAX_SCAN_TABLES 张。
    涂白用的是副本，当前这张表 OCR 补格仍然裁原图，不会被自己涂掉。

    with_images：是否把扫描件里的照片/印章做成 {"kind": "image"} 内容项。
    **PDF 转 Excel 必须传 False**（13.5 第 3 条：Excel 只要数据，不插图）：
      - 少做一遍找图与 JPEG 裁图，扫描件导出快一截；
      - 更关键的是，不插图就**不能剔掉"图里的字"** —— 印章压住的落款在 Excel 里
        本该以文字形式保留，剔掉等于丢数据。
    """
    img_w, _ = pil.size
    # 灰度图只算一次：字号/加粗判据要按行裁原始像素量墨密度
    gray = np.asarray(pil.convert("L"))

    def _wrap(ps):
        return [{"kind": "para", "para": p, "y": p["top"]} for p in ps]

    # 先试表格重建。失败不报错，退回文字行输出，
    # 但把原因记下来，汇总时告诉用户"这页有表但没重建"。
    # 网格先一次算齐（一页可能不止一张表），再逐张填格。
    # mode="text"（仅提取文字）：不找表，整页 OCR 行按顺序出段落。
    hits = []
    if mode != "text":
        hits, _reason, _counts = find_grids(pil, max_tables=MAX_SCAN_TABLES)

    # 补识别漏检行（表单页/淡字页）：检测器整块漏掉的行在这里逐行补回来。
    # 必须在找表之后做 —— 表格区里的"横带"是格子线，不能当漏检文字。
    items = formpage.rescan_missing_lines(
        pil, items, stats, exclude_boxes=[h.bbox for h, _r, _c in hits]
    )
    strong = [d for d in items if not d.get("weak")]
    tables = []
    for hit, _r, _c in hits:
        table = rebuild_table(pil, items, cell_ocr=_cell_ocr, grid=hit)
        if not table.ok:
            key = table.reason.split("(")[0]
            stats["scan_table_failed"][key] = stats["scan_table_failed"].get(key, 0) + 1
            continue
        tables.append(table)
        stats["scan_tables"] += 1
        stats["scan_table_cells"] += table.grid.rows * table.grid.cols

    if not hits and mode != "text":
        # 这页根本没找到线：沿用"疑似表格"判断，决定要不要告诉用户"有表没转成"
        probe = rebuild_table(pil, items, cell_ocr=_cell_ocr)
        if probe.likely:
            key = probe.reason.split("(")[0]
            stats["scan_table_failed"][key] = stats["scan_table_failed"].get(key, 0) + 1

    if not tables:
        out = _wrap(_paras_from_items(strong, stats, img_w, gray))
        if not with_images:
            return out
        return _with_pictures(out, strong, items, pil, [], stats)

    # 表之间、表前后的文字各成一段落组：不能跨表聚行，否则表上表下会被合成一段
    out = []
    cursor = 0.0
    for table in tables:
        top, bottom = table.grid.bbox[1], table.grid.bbox[3]
        band = [d for d in strong if d["top"] >= cursor and d["bottom"] < top - 2]
        out.extend(_wrap(_paras_from_items(band, stats, img_w, gray)))
        out.append({"kind": "table", "rows": table.rows, "merges": table.merges, "y": top})
        cursor = bottom + 2
    tail = [d for d in strong if d["top"] >= cursor]
    out.extend(_wrap(_paras_from_items(tail, stats, img_w, gray)))
    table_boxes = [t.grid.bbox for t in tables] + [h.bbox for h, _r, _c in hits]
    if not with_images:
        return out
    return _with_pictures(out, strong, items, pil, table_boxes, stats)


def _with_pictures(out, strong, items, pil, table_boxes, stats) -> list:
    """
    把扫描件里的照片/印章插进内容流，并剔掉"落在图里"的文字行。

    为什么要剔：一张照片被裁进 Word 后，里面的字已经在图上了；OCR 再把同一批字
    输出一遍就是双份，用户看到的是一段字跟着一张同样内容的图，版面立刻乱。
    代价是这些字变成了图片，不能再编辑 —— 这是"扫描件里的图要不要"必然的取舍，
    主人已明确要（主要场景就是扫描件）。
    """
    pics, _kept = find_scan_pictures(pil, strong, table_boxes, stats, mask_items=items)
    if not pics:
        return out

    covered = []
    for pic in pics:
        covered.extend([d for d in strong if _inside_ratio(d, pic["box"]) >= 0.7])
    if covered:
        out = [it for it in out if not (it["kind"] == "para" and it["para"] in covered)]
        # 段落是聚行后的合成体，逐条再查一遍：合成段的 y 落进图里的也去掉
        out = [
            it
            for it in out
            if not (
                it["kind"] == "para"
                and any(_inside_ratio({"x0": it["para"]["x0"], "x1": it["para"]["x1"],
                                       "top": it["para"]["top"], "bottom": it["para"]["bottom"]},
                                      pic["box"]) >= 0.7 for pic in pics)
            )
        ]

    for pic in sorted(pics, key=lambda p: p["box"][1]):
        x0, top, x1, bottom = pic["rect"]
        item = {
            "kind": "image",
            "data": pic["data"],
            "w": (x1 - x0) / RENDER_SCALE,
            "h": (bottom - top) / RENDER_SCALE,
            "x0": x0 / RENDER_SCALE,
            "x1": x1 / RENDER_SCALE,
            "y": top,
        }
        pos = next((k for k, it in enumerate(out) if it["y"] > top), len(out))
        out.insert(pos, item)
    return out


def convert_scanned_page(pdf_doc, page_idx: int, doc, stats: dict, sections=None, mode: str = "layout") -> bool:
    """
    OCR 并转换一页扫描件。返回转正后这页是否横版（宽 > 高）。

    横竖以**转正后**的图为准：横版表格被竖着扫进竖版页时，转正后才是横版，
    Word 里这几页要横过来放（sections 传入时会先切到对应方向的节再写内容）。
    """
    pil, items, _angle = read_scanned_page(pdf_doc, page_idx, stats)
    landscape = pil.size[0] > pil.size[1]
    if sections is not None:
        sections.begin(landscape)
    # 翻拍特征在转正后的图上算，方向不影响结论
    stats["photo_scores"].append(estimate_photo_likelihood(pil))
    if not items:
        return landscape

    img_w, _ = pil.size
    for item in scan_page_items(pil, items, stats, mode):
        if item["kind"] == "para":
            write_paragraph(doc, item["para"], stats, img_w)
            stats["ocr_lines"] += item["para"].get("line_count", 1)
        elif item["kind"] == "image":
            # 图块的 w/h/x0 已经换算成 pt，页宽也要给 pt（渲染图是 pt*RENDER_SCALE）
            write_image(doc, item, stats, img_w / RENDER_SCALE)
        else:
            write_table(doc, item["rows"], stats, merges=item.get("merges"))
    return landscape
