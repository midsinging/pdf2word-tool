# -*- coding: utf-8 -*-
"""
文字版 PDF 的内嵌图片（XObject）取图、配对与过滤。

为什么要单独一个模块：
  - 取图是"两个库配对"的活：pdfplumber 给位置（bbox, pt）与 name，
    pypdf 给同一个 name 的原始字节；两者的 name 只差一个扩展名。
  - 过滤规则（水印/装饰线/表格截图）要能单独喂构造数据做单测，
    不能绑死在整页流程里。

扫描件不走这条路：整页就是一张位图，插进去等于"图 + 识别出的字"双份，
版面立刻乱（开工手册 13.4）。这里只处理文字版 PDF 里真正的嵌入图。
"""

from __future__ import annotations

import io
import os

from PIL import Image

# 一边短于 12pt、或像素面积小于 1000 的，多半是分隔线、装饰点、水印碎片。
# 插进 Word 只会变成一行空白，还会让用户以为"插错了图"。
MIN_SIDE_PT = 12.0
MIN_PIXELS = 1000

# 水印/底图：覆盖页面 70% 以上，且这块区域里压着半页以上的字 —— 插进去整页被盖住
COVER_PAGE_RATIO = 0.70
COVER_TEXT_RATIO = 0.50

# 与表格区重叠 60% 以上 -> 当"表格截图"处理：表格已经写成 Word 表格了，
# 再插一遍图就是双份（WPS 那 27 张碎片正是这种判定的失败产物，别学）。
IN_TABLE_RATIO = 0.60

# python-docx 能直接插、且能原样保真的格式：原字节直接塞，不重新编码。
# 其余（JPX/JPEG2000、CMYK、索引色等）统一转 PNG —— 转一次会变大，但插得进去。
_KEEP_FORMATS = {"PNG", "JPEG", "GIF", "BMP", "TIFF"}
_RGB_MODES = {"RGB", "L", "LA", "RGBA"}

# 压缩（主人选的是"压缩形式"）：照片体积是产物 docx 变大的唯一来源。
# 长边超过 1600px 对 A4 正文没有意义（正文宽约 450pt，1600px 已是 250dpi+）；
# 300KB 以上的 PNG 基本都是照片，转 JPEG 能小一个数量级，图表/截图不会这么大。
MAX_IMAGE_PIXELS = 1600
LARGE_PNG_BYTES = 300_000
JPEG_QUALITY = 85

# 跳过原因 -> 给人看的说法（hints 里用）
REASON_LABELS = {
    "too_small": "太小（分隔线/装饰）",
    "in_table": "表格内的小图",
    "watermark": "水印/底图",
    "no_data": "取不出原始数据",
    "undecodable": "图片格式解不开",
    "write_error": "写入失败",
    "source_unavailable": "取图通道不可用（文件结构或加密解不开）",
}


def _area(box) -> float:
    return max(0.0, box[2] - box[0]) * max(0.0, box[3] - box[1])


def _overlap(a, b) -> float:
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    if w <= 0 or h <= 0:
        return 0.0
    return w * h


def _name_map(pdf_page) -> dict:
    """
    pypdf 的页图片 -> {name: bytes}。

    pypdf 的 name 形如 `FormXob.<hash>.png`，pdfplumber 是 `FormXob.<hash>`，
    所以同名和去扩展名两种键都塞进去，配对时只查一次。
    同一张图在多页复用时每页都会出现一次，这是正常的（每页都要插）。
    """
    out = {}
    try:
        images = list(pdf_page.images)
    except Exception:
        return out
    for im in images:
        if isinstance(im, dict):
            name, data = im.get("name", ""), im.get("data")
        else:
            name, data = getattr(im, "name", ""), getattr(im, "data", None)
        if not name or not data:
            continue
        out.setdefault(name, data)
        out.setdefault(os.path.splitext(name)[0], data)
    return out


def _to_jpeg(img: Image.Image, quality: int = JPEG_QUALITY) -> bytes:
    """转 JPEG：透明底铺白（Word 里透明会变黑块）。"""
    target = img
    if img.mode in ("RGBA", "LA", "P"):
        target = img.convert("RGBA")
        bg = Image.new("RGB", target.size, (255, 255, 255))
        bg.paste(target, mask=target.split()[-1])
        target = bg
    elif img.mode not in ("RGB", "L"):
        target = img.convert("RGB")
    buf = io.BytesIO()
    target.save(buf, format="JPEG", quality=quality, optimize=True)
    return buf.getvalue()


def normalize(data: bytes):
    """
    把原始字节变成 python-docx 插得进去、且体积合理的字节。

    返回 (bytes | None, PIL.Image | None, 失败原因 | None)。
      - 可原样用的格式且不需要压缩 -> 原字节（不重编码，保真）
      - 大 PNG（多半是照片）、长边过大、或格式插不进去 -> 转 JPEG / 缩到长边 1600
      - 解不开 -> 返回原因，**不抛异常**（一张坏图不能废掉整份文件）
    """
    try:
        img = Image.open(io.BytesIO(data))
        img.load()
    except Exception:
        return None, None, "undecodable"

    fmt = (img.format or "").upper()
    too_big = max(img.size) > MAX_IMAGE_PIXELS
    if fmt in _KEEP_FORMATS and not too_big and not (fmt == "PNG" and len(data) > LARGE_PNG_BYTES):
        # 原样留：Word 认这几种格式（含 CMYK/索引色/单色），重编码只会更糊更大
        return data, img, None

    try:
        if too_big:
            ratio = MAX_IMAGE_PIXELS / float(max(img.size))
            img = img.resize((max(int(img.width * ratio), 1), max(int(img.height * ratio), 1)))
        return _to_jpeg(img), img, None
    except Exception:
        return None, None, "undecodable"


def page_images(page, pdf_page, table_bboxes=(), reasons: dict = None) -> list:
    """
    一页文字版 PDF 里值得插进 Word 的图。

    page        pdfplumber 的页（bbox 单位 pt）
    pdf_page    pypdf 同一页（取原始字节）
    table_bboxes 本页表格的 (x0, top, x1, bottom)，用来躲开"表格截图"
    reasons     传入则把跳过原因累加进去（stats["image_skip_reasons"]）

    返回 [{"data": bytes, "w": pt, "h": pt, "x0": pt, "top": pt, "x1": pt, "bottom": pt}]
    """
    items = []
    reasons = reasons if reasons is not None else {}
    raw_images = list(page.images or [])
    if not raw_images:
        return items

    names = _name_map(pdf_page)
    page_area = max(float(page.width) * float(page.height), 1.0)
    chars = page.chars or []
    total_chars = max(len(chars), 1)

    for im in raw_images:
        x0, top = float(im.get("x0", 0)), float(im.get("top", 0))
        x1, bottom = float(im.get("x1", 0)), float(im.get("bottom", 0))
        box = (x0, top, x1, bottom)
        w, h = x1 - x0, bottom - top

        if w < MIN_SIDE_PT or h < MIN_SIDE_PT:
            reasons["too_small"] = reasons.get("too_small", 0) + 1
            continue

        name = im.get("name") or ""
        data = names.get(name) or names.get(os.path.splitext(name)[0])
        if not data:
            reasons["no_data"] = reasons.get("no_data", 0) + 1
            continue

        payload, pil, fail = normalize(data)
        if payload is None:
            reasons[fail] = reasons.get(fail, 0) + 1
            continue

        if pil.size[0] * pil.size[1] < MIN_PIXELS:
            reasons["too_small"] = reasons.get("too_small", 0) + 1
            continue

        area = _area(box)
        if any(_overlap(box, tb) >= area * IN_TABLE_RATIO for tb in table_bboxes):
            reasons["in_table"] = reasons.get("in_table", 0) + 1
            continue

        if area / page_area >= COVER_PAGE_RATIO:
            inside = sum(
                1
                for c in chars
                if x0 <= (c["x0"] + c["x1"]) / 2 <= x1 and top <= (c["top"] + c["bottom"]) / 2 <= bottom
            )
            if inside / total_chars >= COVER_TEXT_RATIO:
                reasons["watermark"] = reasons.get("watermark", 0) + 1
                continue

        items.append(
            {
                "data": payload,
                "w": w,
                "h": h,
                "x0": x0,
                "top": top,
                "x1": x1,
                "bottom": bottom,
            }
        )
    return items
