# -*- coding: utf-8 -*-
"""
表单页处理：补识别漏检行 + 按表单列重排。

### 为什么需要（2026-12-06 诊断，纠正了上一版结论）

购房合同少了 12% 文字。上一版对比报告把原因写成"两列标签+勾选项被并成一行"，
**这个判断是错的**。逐页核对后真实原因是两个：

1. **整行没被检测到**。RapidOCR 的检测器（DB）在这类淡字、微斜的密集页上会整块漏框，
   但**把同一行单独裁出来做识别，得分 0.94、一字不差**（实测第 27 页顶部三行：
   "交付的商品房达不到本附件约定装修标准的…"）。所以补识别是可行的：
   逐行切、直接送**行识别器**，绕开检测器。
2. **表单行的答案被拆成独立段**。这类页面是"标签行 + 下划线上的答案行"，
   答案行起点缩进到标签中间、只占小半行，聚行后被当成新段落，
   于是一条条款被拆成"标签 / 答案 / 标签 / 答案"的碎段。

### 两件事分别在哪

- `rescan_missing_lines`：找"有墨、但没有任何文本框覆盖"的横带，逐行识别补进来。
- `join_form_answers`：把"标签行 + 紧跟的短答案行"并成一条，恢复成可读的条款。

判据都写在常量里并注明实测值；改阈值前先看 `tests/test_formpage.py`。
"""

from __future__ import annotations

import cv2
import numpy as np

# 墨点阈值：<160 算有墨（扫描件底色 240+，淡字 120~150，都抓得住）
INK_LEVEL = 160

# 一行墨点数低于这个值，当噪声（斑点、装订线阴影）跳过
MIN_BAND_INK = 25

# 横带高度的合理区间：太薄是残留线，太厚是表格/图块，都不当"漏检的文字行"
BAND_MIN_H = 12
BAND_MAX_H = 90

# 补识别接受线：行识别器给的分（实测这类行 0.9 以上；低于 0.5 多半是噪声）
RESCAN_MIN_SCORE = 0.5

# 行带切分：行内空隙小于这个像素认为仍是同一行（2 倍渲染下正文行高 28~34）
BAND_GAP = 4

# 表单页判定：含勾选标记的行达到这个数，就按表单页处理
FORM_CHECKBOX = "【】√×□☑"
FORM_MIN_LINES = 3

# 答案行判据（实测附件页）：长度 < 40 字、起点比标签行右移 8px 以上、且标签行里有勾选框
ANSWER_MAX_LEN = 40
ANSWER_MIN_INDENT = 8


def _clean(text: str) -> str:
    """去掉首尾识别杂点（与 scanpage._clean_edges 同一规则，lazy import 避免循环依赖）。"""
    from .scanpage import _clean_edges

    return _clean_edges(text)


def estimate_shear(gray, bands=None) -> float:
    """
    估计"文字行的斜率 k = dy/dx"，用剪切把行摆平（不用旋转）。

    为什么是剪切不是旋转：切行只需要行水平，剪切（y += k·x）不改变横向坐标，
    切出来的行带左右两端的 x 还是原来的 x，坐标换算只动 y，简单且没有旋转空白。
    做法：取墨最多的那条带，分别算左半 / 右半的墨点平均 y，斜率 = Δy / Δx。
    实测合同附件页 ≈ -0.019（1.1°）：整页 OCR 认得出字，但按横带切行会切到邻行字尾，
    补出来的行开头顶上噪声（"定处理"→"体更行"）。
    """
    gray = np.asarray(gray)
    if bands is None:
        bands = ink_bands(gray)
    best = None
    for y0, y1 in bands:
        if y1 - y0 < BAND_MIN_H or y1 - y0 > BAND_MAX_H:
            continue
        band = gray[y0:y1]
        ink = band < INK_LEVEL
        if ink.sum() < MIN_BAND_INK * 4:
            continue
        if best is None or ink.sum() > best[0]:
            best = (int(ink.sum()), y0, y1)
    if not best:
        return 0.0
    _, y0, y1 = best
    band = gray[y0:y1] < INK_LEVEL
    w = band.shape[1]
    mid = w // 2
    left = np.nonzero(band[:, :mid])
    right = np.nonzero(band[:, mid:])
    if left[0].size < 50 or right[0].size < 50:
        return 0.0
    dy = float(right[0].mean()) - float(left[0].mean())
    dx = float((mid + right[1].mean()) - left[1].mean())
    if dx <= 0:
        return 0.0
    return max(-0.06, min(0.06, dy / dx))


def shear_level(pil, k: float):
    """把整页按 y ← y − k·x 剪切，使文字行水平。返回 (新图, 还原函数)。"""
    if abs(k) < 1e-4:
        return pil, (lambda y, x: y)
    arr = np.asarray(pil.convert("RGB"))
    h, w = arr.shape[:2]
    m = np.float32([[1, 0, 0], [-k, 1, 0]])
    out = cv2.warpAffine(arr, m, (w, h), flags=cv2.INTER_LINEAR,
                         borderMode=cv2.BORDER_CONSTANT, borderValue=(255, 255, 255))

    def unmap(y, x):
        return y + k * x

    from PIL import Image

    return Image.fromarray(out), unmap


def ink_bands(gray) -> list:
    """按行投影切出"有墨"的横带 [(y0, y1), ...]。"""
    ink = (gray < INK_LEVEL).sum(axis=1)
    bands = []
    start = None
    gap = 0
    for y, v in enumerate(ink):
        if v >= 3:
            if start is None:
                start = y
            gap = 0
        elif start is not None:
            gap += 1
            if gap > BAND_GAP:
                bands.append((start, y - gap))
                start = None
                gap = 0
    if start is not None:
        bands.append((start, len(ink) - 1))
    return bands


def _line_height(items, default: float = 30.0) -> float:
    """本页行高中位数（用来判断一条横带里有几行）。"""
    hs = sorted(it["bottom"] - it["top"] for it in items if len(it["text"].strip()) >= 4)
    if len(hs) < 4:
        return default
    return float(hs[len(hs) // 2]) or default


def split_band(gray, y0: int, y1: int, line_h: float) -> list:
    """
    把一条（可能是好几行的）横带按"行芯"切开，返回 [(y0, y1), ...]。

    为什么要切：实测第 27 页顶部三行被行投影粘成一条 85px 的带，
    整条送检测/识别都读不出东西；同一行单独送进去 0.94、一字不差。
    所以切成单行是关键。切法用**相对阈值**找行芯：
    阈值取本带最大墨点数的 22%（实测行间空隙 3~20，行芯 60~165），
    绝对阈值（如"墨点>3 算有字"）会把行间空隙也算成有字，切不开。
    """
    if y1 - y0 <= line_h * 1.3:
        return [(y0, y1)]
    prof = (gray[y0:y1] < INK_LEVEL).sum(axis=1)
    if prof.size == 0:
        return [(y0, y1)]
    thr = max(10.0, float(prof.max()) * 0.22)
    cores = []
    start = None
    for i, v in enumerate(prof):
        if v >= thr:
            if start is None:
                start = i
        elif start is not None:
            if i - start >= 8:
                cores.append((y0 + start, y0 + i))
            start = None
    if start is not None and len(prof) - start >= 8:
        cores.append((y0 + start, y0 + len(prof)))
    if len(cores) <= 1:
        return [(y0, y1)]
    out = []
    for a, b in cores:
        a2, b2 = max(a - 3, y0), min(b + 3, y1)
        if out and a2 <= out[-1][1]:
            out[-1] = (out[-1][0], max(out[-1][1], b2))
        else:
            out.append((a2, b2))
    return out


def _covered(band, items, pad: float = 6.0) -> bool:
    """这条横带是否已有文本框覆盖（覆盖一半以上就算，避免重复识别同一行）。"""
    y0, y1 = band
    h = max(y1 - y0, 1)
    for it in items:
        ov = min(y1, it["bottom"]) - max(y0, it["top"])
        if ov >= h * 0.5:
            return True
    return False


def _in_box(band, boxes) -> bool:
    y0, y1 = band
    cy = (y0 + y1) / 2
    for x0, top, x1, bottom in boxes or ():
        if top - 2 <= cy <= bottom + 2:
            return True
    return False


def _band_slope(gray_band) -> float:
    """一条带自己的斜率（左半/右半墨点平均 y 之差 ÷ 半宽）。"""
    ink = gray_band < INK_LEVEL
    if ink.sum() < MIN_BAND_INK * 4:
        return 0.0
    w = ink.shape[1]
    mid = w // 2
    left = np.nonzero(ink[:, :mid])
    right = np.nonzero(ink[:, mid:])
    if left[0].size < 40 or right[0].size < 40:
        return 0.0
    dy = float(right[0].mean()) - float(left[0].mean())
    dx = float((mid + right[1].mean()) - left[1].mean())
    if dx <= 0:
        return 0.0
    return max(-0.08, min(0.08, dy / dx))


def _shear_crop(rgb, k: float):
    """把一条横带按 y ← y − k·x 摆平（只影响这条带，页级斜率不鲁棒）。"""
    if abs(k) < 1e-4:
        return rgb
    h, w = rgb.shape[:2]
    m = np.float32([[1, 0, 0], [-k, 1, 0]])
    return cv2.warpAffine(rgb, m, (w, h), flags=cv2.INTER_LINEAR,
                          borderMode=cv2.BORDER_CONSTANT, borderValue=(255, 255, 255))


def rescan_missing_lines(pil, items, stats: dict, exclude_boxes=()) -> list:
    """
    补识别"有墨但没被检测到"的整行，返回（原 items + 补出来的块）。

    流程：行投影切带 → 跳过已被覆盖的带 / 表格区 / 过高过薄的带 →
      取带（上下各留 6px、按墨迹收左右边）→ **按本带斜率剪切摆平** →
      再按行芯切成单行 → 每行放大 2 倍送**行识别器**（不用检测器）。

    两个关键点（都是实测出来的）：
      1. 单行送行识别器读得出来（0.94），整页送检测器就是漏 —— 所以绕开检测器；
      2. 页是斜的（合同附件页 1~2°），不摆平就按横带切，会切到邻行字尾，
         补出来的行开头带噪声（"定处理"→"家处理。"）。斜率按**每条带自己算**，
         不用全页一个值：扫描件的倾斜并不均匀。
    """
    if not items and not exclude_boxes:
        return list(items)
    rgb_full = np.asarray(pil.convert("RGB"))
    gray = np.asarray(pil.convert("L"))
    h, w = gray.shape[:2]

    # 与 scanpage 共用同一把 OCR 串行锁：CLI 支持 -j 并发（多个文件同时转），
    # RapidOCR 的推理会话没有线程安全保证。这里早先漏了锁，是全链路唯一
    # 一处不加锁的 OCR 调用 —— 并发跑扫描件时会和别的线程抢同一个 onnx 会话。
    # 只能函数内导入：scanpage 在模块顶层就 import 了 formpage，顶层反向导入会成环。
    from .scanpage import get_ocr, _ocr_lock

    ocr = get_ocr()
    added = []
    line_h = _line_height(items)
    for y0, y1 in ink_bands(gray):
        if y1 - y0 < BAND_MIN_H or y1 - y0 > BAND_MAX_H:
            continue
        if _covered((y0, y1), items) or _in_box((y0, y1), exclude_boxes):
            continue
        top = max(y0 - 6, 0)
        bottom = min(y1 + 6, h)
        band_gray = gray[top:bottom, :]
        cols = np.where((band_gray < INK_LEVEL).sum(axis=0) > 0)[0]
        if cols.size == 0:
            continue
        x0, x1 = int(cols[0]), int(cols[-1]) + 1
        if int((band_gray[:, x0:x1] < INK_LEVEL).sum()) < MIN_BAND_INK:
            continue

        k = _band_slope(gray[y0:y1, :])
        band_rgb = _shear_crop(rgb_full[top:bottom, max(x0 - 4, 0):min(x1 + 4, w)], k)
        band_gray = cv2.cvtColor(band_rgb, cv2.COLOR_RGB2GRAY)

        for sy0, sy1 in split_band(band_gray, 0, band_rgb.shape[0], line_h):
            seg = band_rgb[sy0:sy1]
            if seg.size == 0 or min(seg.shape[:2]) < 8:
                continue
            seg_gray = band_gray[sy0:sy1]
            if int((seg_gray < INK_LEVEL).sum()) < MIN_BAND_INK:
                continue
            big = cv2.resize(seg[:, :, ::-1], None, fx=2, fy=2, interpolation=cv2.INTER_CUBIC)
            try:
                with _ocr_lock:
                    recs, _ = ocr.text_recognizer([big])
            except Exception:
                continue
            if not recs:
                continue
            text, score = recs[0]
            text, score = _clean(str(text).strip()), float(score)
            if not text or score < RESCAN_MIN_SCORE:
                continue
            # 剪切的逆变换：y_page = y_local + top + k·x。注意 **x 是裁剪局部坐标** ——
            # _shear_crop 是在裁剪数组上做的（warpAffine 的 x 从 0 起），不是页坐标。
            # 参考 x 取裁剪中线（行是斜的，单一 y 值只能代表中线处）：
            #   y_top = top + sy0 + k·(crop_w/2)
            # 早先这里拿**页坐标**的中线 (L+R)/2 去乘 k，与剪切差一个 k·L
            # （L=裁剪左缘；斜页上实测 7.3px，极端 20~40px）—— 去重要用**换算回页坐标**
            # 的上下边，不能拿带内局部坐标去比：斜页上两者差 k·cx（1.1° 时约 11px），
            # 正好和"重叠过半"的判据同量级，会把重复行判成不重复（实测重复段落就出在这）。
            x_left = max(x0 - 4, 0)
            x_right = min(x1 + 4, w)
            cx = (x_right - x_left) / 2.0
            y_top = float(top + sy0 + k * cx)
            y_bottom = float(top + sy1 + k * cx)
            if _is_duplicate(added, items, text, y_top, y_bottom):
                continue
            added.append(
                {
                    "text": text,
                    "score": score,
                    "x0": float(x_left),
                    "x1": float(x_right),
                    "top": y_top,
                    "bottom": y_bottom,
                    "weak": False,
                }
            )

    if added:
        stats["rescanned_lines"] = stats.get("rescanned_lines", 0) + len(added)
    return list(items) + added


def _is_duplicate(added, items, text: str, top: float, bottom: float) -> bool:
    """
    补出来的行是不是已经有了（防重复）。

    为什么会有重复：一条横带里 OCR 只认出了其中一行，整条带就不算"被覆盖"，
    补识别会把这条带的三行全补一遍，其中一行就重复了（实测褡裢出现 12 处重复段）。
    判据：同一纵向位置（重叠过半）上已有同文（去空白后相同或一方含另一方）。
    """
    t = _norm(text)
    if len(t) < 4:
        return False
    for it in list(items) + list(added):
        ov = min(bottom, it["bottom"]) - max(top, it["top"])
        if ov <= (bottom - top) * 0.4:
            continue
        u = _norm(it.get("text", ""))
        if not u:
            continue
        if u == t or (len(u) >= 6 and (u in t or t in u)):
            return True
    return False


def _norm(text: str) -> str:
    return "".join((text or "").split())


def is_form_page(line_objs) -> bool:
    """这一页像不像"勾选式表单"：含勾选标记的行够多。"""
    n = sum(1 for l in line_objs if any(c in l["text"] for c in FORM_CHECKBOX))
    return n >= FORM_MIN_LINES


def join_form_answers(line_objs, page_width: float):
    """
    把"标签行 + 紧跟的短答案行"并成一条，返回 (新行列表, 合并了几条)。

    形态（购房合同附件六实测）：

        （1）内墙：【涂料×】【壁纸×】【 × 】；     ← 标签行，选项用【】勾选
                  内墙：石膏抹灰砂浆平面            ← 答案行，起点缩进、只占小半行

    答案行本来就属于上面那条，独立成段时读起来是"半句话"。
    只在前一行确实带勾选标记、答案行够短、且起点缩进时才并，避免把正常段落吃掉。
    """
    out = []
    joined = 0
    prev = None
    for ln in line_objs:
        if prev is not None:
            has_box = any(c in prev["text"] for c in "【】")
            short = len(ln["text"]) <= ANSWER_MAX_LEN
            indented = ln["x0"] - prev["x0"] >= ANSWER_MIN_INDENT
            close = ln["top"] - prev["bottom"] <= max(prev.get("h_px", 20), 10) * 1.2
            if has_box and short and indented and close:
                prev["text"] = prev["text"] + ln["text"]
                prev["x1"] = max(prev["x1"], ln["x1"])
                prev["bottom"] = ln["bottom"]
                prev["line_count"] = prev.get("line_count", 1) + 1
                joined += 1
                continue
        out.append(ln)
        prev = ln
    return out, joined
