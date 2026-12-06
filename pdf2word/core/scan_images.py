# -*- coding: utf-8 -*-
"""
扫描件里的照片与印章：在整页位图里找"值得插进 Word 的图块"。

为什么不能照搬文字版那条路：扫描件整页就是一张位图，直接把页面插进 Word
就是"图 + 识别出的字"双份，版面立刻乱（开工手册 13.4）。所以这里做的是
**区域判定**：先把已经 OCR 出来的文字区域排除，剩下的成块墨迹里挑出
照片；印章单独按红色像素找。

判据都是可解释的形态特征，不是模型：
  照片：成块（填满自己的外接矩形）、有层次（灰度标准差够大）、够大、不像细线
  印章：红色为主、接近方形/圆形、尺寸在 1.5~8cm 这个区间、且不是"一个红字"
       （一个红字的 bbox 会被某一行文字的 bbox 完整盖住，印章不会）

已知代价：图里的文字随图一起走（从 OCR 结果里剔掉），否则会出现同一句话
既在图里、又在正文里。剔掉后那句话由图片承载，清晰度取决于渲染倍率。
"""

from __future__ import annotations

import io

import cv2
import numpy as np
from PIL import Image

# 渲染倍率：与 scanpage.RENDER_SCALE 一致（2.0）。这里单独写一份而不是 import，
# 免得 scan_images <- scanpage -> scan_images 形成循环导入；调用方必须传同一个值。
JPEG_QUALITY = 82
MAX_SIDE_PX = 1500  # 长边上限：再大对 Word 没意义，只增体积

# 照片：外接矩形面积与填满程度。实测扫描公文里的插图多是 3cm 以上、
# 填满率 0.55~0.95；正文行即使被闭运算粘在一起，填满率也上不去（行距大）。
# 实测（2026-12-06，英语试卷/褡裢/购房合同三份真实件）：插图外接矩形 99~400px 见方、
# 填满率 0.51~0.71；正文行被闭运算粘成的块填满率只有 0.01~0.12 —— 填满率是主判据。
MIN_PHOTO_SIDE = 48      # px（2 倍渲染下 ≈ 24pt ≈ 0.85cm）
MIN_PHOTO_AREA = 8000    # px²
MIN_PHOTO_FILL = 0.30
MIN_PHOTO_STD = 12.0     # 灰度标准差：纯色块（页眉色带、红头底纹）不算照片
# 宽高比上限 5.5：正文"横条"（一行或两行字）常被粘成长条（实测 6.7~31），
# 照片/插图不会有这么扁。下限定 0.2 挡住竖条（页边注、装订线）。
PHOTO_ASPECT = (0.2, 5.5)
# 块里整行文字太多 -> 是正文，不是图（实测漏认成图的横条里都有 2 行以上整行文字）
MAX_PHOTO_TEXT_LINES = 1
# 墨迹阈值：235 会把纸面纹理也算成墨（实测空白区填满率能到 0.3，空白块被当图）；
# 200 以下才是字/线/图，扫描件的主体内容都在这个范围。
INK_THRESHOLD = 200

# 印章：红色像素连通域。实测红头小字约 55px 高、公章直径 250~400px（2 倍渲染），
# 所以 120px 这条线既不会把红字当章，也不会漏掉小一些的章。
MIN_SEAL_SIDE = 120
MIN_SEAL_AREA = 1200
MAX_SEAL_PAGE_RATIO = 0.20   # 超过页面 1/5 的红块是底纹/红头满版，不是章
MIN_SEAL_FILL = 0.06         # 空心环的填满率就这个量级
SEAL_ASPECT = (0.45, 2.2)
# 一个红字会被单行文字的 bbox 整个盖住；印章跨好几行，盖不住
TEXT_COVER_LIMIT = 0.80


def _red_mask(arr: np.ndarray) -> np.ndarray:
    """红章像素：R 明显高于 G/B。扫描件的章常有偏品红/橙，所以用"差值"不用绝对色。"""
    r = arr[:, :, 0].astype(np.int16)
    g = arr[:, :, 1].astype(np.int16)
    b = arr[:, :, 2].astype(np.int16)
    return ((r > 100) & (r - g > 45) & (r - b > 45)).astype(np.uint8)


def _text_mask(shape, items, table_boxes) -> np.ndarray:
    """把 OCR 已认出的文字区域（含表格区）涂成 1，剩下的才是"可能非文字"。"""
    mask = np.zeros(shape[:2], np.uint8)
    pad = 6
    for it in items:
        x0, x1 = int(it["x0"]) - pad, int(it["x1"]) + pad
        top, bottom = int(it["top"]) - pad, int(it["bottom"]) + pad
        cv2.rectangle(mask, (max(x0, 0), max(top, 0)), (min(x1, shape[1] - 1), min(bottom, shape[0] - 1)), 1, -1)
    for x0, top, x1, bottom in table_boxes:
        cv2.rectangle(mask, (int(x0), int(top)), (int(x1), int(bottom)), 1, -1)
    return mask


def _crop_jpeg(pil: Image.Image, box) -> bytes:
    """裁图并压成 JPEG：主人选的是"压缩形式"，长边也会被限住。"""
    x0, top, x1, bottom = box
    crop = pil.crop((x0, top, x1, bottom))
    if max(crop.size) > MAX_SIDE_PX:
        ratio = MAX_SIDE_PX / float(max(crop.size))
        crop = crop.resize((max(int(crop.width * ratio), 1), max(int(crop.height * ratio), 1)))
    buf = io.BytesIO()
    crop.convert("RGB").save(buf, format="JPEG", quality=JPEG_QUALITY, optimize=True)
    return buf.getvalue()


def _text_lines_inside(box, items) -> int:
    """完全落在 box 里的文本行数量。整行文字多了就是正文块，不是插图（实测横条误判）。"""
    count = 0
    for it in items:
        if (
            it["x0"] >= box[0] - 4
            and it["x1"] <= box[2] + 4
            and it["top"] >= box[1] - 4
            and it["bottom"] <= box[3] + 4
        ):
            count += 1
    return count


def _covered_by_one_item(box, items) -> bool:
    """box 是否被某一条 OCR 文本行的 bbox 盖住 ≥80% —— 是则多半是"红字"而不是章。"""
    area = max((box[2] - box[0]) * (box[3] - box[1]), 1)
    for it in items:
        ix0, iy0, ix1, iy1 = it["x0"], it["top"], it["x1"], it["bottom"]
        w = min(box[2], ix1) - max(box[0], ix0)
        h = min(box[3], iy1) - max(box[1], iy0)
        if w > 0 and h > 0 and (w * h) / area >= TEXT_COVER_LIMIT:
            return True
    return False


def find_scan_pictures(pil: Image.Image, items, table_boxes=(), stats: dict = None, mask_items=None):
    """
    在一页扫描件上找照片与印章。

    items       要参与"图里的字随图走"判定的文本块（调正文时传强框）
    mask_items  做"已识别文字"遮罩用的文本块（默认同 items；应传全部，含弱框，
                否则小字会被当成非文字、把整行误判成图块）

    返回 (图块列表, 保留的文本块列表)。图块字段：data(JPEG bytes)、x0/top/x1/bottom（px）、
    kind("photo"/"seal")。文本块列表已剔掉"落在图块里"的那些 —— 图里的字随图走，
    不再重复输出一遍。
    """
    pics, kept = [], list(items)
    mask_items = list(mask_items if mask_items is not None else items)
    if pil is None or not mask_items:
        return pics, kept

    arr = np.asarray(pil.convert("RGB"))
    if arr.size == 0:
        return pics, kept
    height, width = arr.shape[:2]
    page_area = float(height * width)
    used_boxes = []

    # ---------------- 照片 ----------------
    gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
    ink = (gray < INK_THRESHOLD).astype(np.uint8)
    if ink.sum():
        candidate = cv2.bitwise_and(ink, cv2.bitwise_not(_text_mask(arr.shape, mask_items, table_boxes)))
        candidate = cv2.morphologyEx(candidate, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
        merged = cv2.morphologyEx(candidate, cv2.MORPH_CLOSE, np.ones((15, 15), np.uint8))
        n, labels, comp, _ = cv2.connectedComponentsWithStats(merged, 8)
        for idx in range(1, n):
            x, y, w, h, area = comp[idx]
            box = (int(x), int(y), int(x + w), int(y + h))
            if w < MIN_PHOTO_SIDE or h < MIN_PHOTO_SIDE or w * h < MIN_PHOTO_AREA:
                continue
            # 只看这一块里的原始墨迹：闭运算会把邻近的噪声也算进连通域
            sub = (labels[y : y + h, x : x + w] == idx) & (candidate[y : y + h, x : x + w] > 0)
            if sub.sum() < MIN_PHOTO_AREA * 0.25:
                continue
            fill = float(sub.sum()) / float(w * h)
            if fill < MIN_PHOTO_FILL:
                continue
            if float(gray[y : y + h, x : x + w][sub].std()) < MIN_PHOTO_STD:
                continue
            if not (PHOTO_ASPECT[0] <= w / float(h) <= PHOTO_ASPECT[1]):
                continue
            if _text_lines_inside(box, mask_items) > MAX_PHOTO_TEXT_LINES:
                continue
            if any(_iou(box, ub) > 0.5 for ub in used_boxes):
                continue
            used_boxes.append(box)
            pics.append({"kind": "photo", "box": box, "_fill": round(fill, 2), "_std": round(float(gray[y:y+h, x:x+w][sub].std()), 1)})

    # ---------------- 印章 ----------------
    red = _red_mask(arr)
    if red.sum() > 500:
        red_closed = cv2.morphologyEx(red, cv2.MORPH_CLOSE, np.ones((7, 7), np.uint8))
        n, labels, comp, _ = cv2.connectedComponentsWithStats(red_closed, 8)
        for idx in range(1, n):
            x, y, w, h, area = comp[idx]
            box = (int(x), int(y), int(x + w), int(y + h))
            if w < MIN_SEAL_SIDE or h < MIN_SEAL_SIDE or area < MIN_SEAL_AREA:
                continue
            if (w * h) / page_area > MAX_SEAL_PAGE_RATIO:
                continue
            if not (SEAL_ASPECT[0] <= w / float(h) <= SEAL_ASPECT[1]):
                continue
            if float(area) / float(w * h) < MIN_SEAL_FILL:
                continue
            if _covered_by_one_item(box, mask_items):
                continue
            if any(_iou(box, ub) > 0.3 for ub in used_boxes):
                continue
            used_boxes.append(box)
            pics.append({"kind": "seal", "box": box, "_fill": round(float(area) / float(w * h), 2)})

    if not pics:
        return pics, kept

    # 印章的 bbox 只是红环，落款字往往比环还宽：按红框裁会把字切成半截
    # （"…环境保护委员会" 只剩 "3环境保护委员会"）。所以把压在章上的整行一起并进裁切框，
    # 这些行随即从文字里剔掉 —— 它们已经完整地在图上了，不会再缺一截、也不会重复。
    for pic in pics:
        if pic["kind"] == "seal":
            pic["box"] = _expand_to_covered_lines(pic["box"], mask_items, (width, height))

    # 图里的字随图走：把落在图块里的文本块剔掉（≥70% 面积在图内）。
    # 剔字必须发生在**裁图成功之后**：图没插成（裁剪/编码失败）时字要留下 ——
    # 早先先剔字再裁图，裁图一失败字也跟着没了，一行字两头都找不着（静默丢字）。
    for pic in pics:
        box = pic["box"]
        inside = [it for it in kept if _inside_ratio(it, box) >= 0.7]
        pad = 2
        x0, top, x1, bottom = box
        x0, top = max(x0 - pad, 0), max(top - pad, 0)
        x1, bottom = min(x1 + pad, width), min(bottom + pad, height)
        try:
            pic["data"] = _crop_jpeg(pil, (x0, top, x1, bottom))
        except Exception:
            pic["data"] = None
        pic["rect"] = (x0, top, x1, bottom)
        if pic["data"]:
            pic["covered_items"] = inside
            kept = [it for it in kept if it not in inside]
        else:
            pic["covered_items"] = []

    if stats is not None:
        stats["scan_photos"] = stats.get("scan_photos", 0) + sum(
            1 for p in pics if p["kind"] == "photo" and p.get("data")
        )
        stats["scan_seals"] = stats.get("scan_seals", 0) + sum(
            1 for p in pics if p["kind"] == "seal" and p.get("data")
        )
    return [p for p in pics if p.get("data")], kept


def _iou(a, b) -> float:
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    if w <= 0 or h <= 0:
        return 0.0
    inter = w * h
    union = (a[2] - a[0]) * (a[3] - a[1]) + (b[2] - b[0]) * (b[3] - b[1]) - inter
    return inter / union if union > 0 else 0.0


def _inside_ratio(item, box) -> float:
    """文本块有多大比例落在图块里（按面积算）。"""
    area = max((item["x1"] - item["x0"]) * (item["bottom"] - item["top"]), 1)
    w = min(item["x1"], box[2]) - max(item["x0"], box[0])
    h = min(item["bottom"], box[3]) - max(item["top"], box[1])
    if w <= 0 or h <= 0:
        return 0.0
    return (w * h) / area


def _expand_to_covered_lines(box, items, size, pad: int = 6):
    """
    把"压在章上的整行文字"并进裁切框，并限制在页面之内。

    只并**行中心落在章里**的行：章边上的邻行（附注、页码）不并，
    否则裁出来会带上一整行无关内容。
    """
    x0, top, x1, bottom = box
    seal_w = max(x1 - x0, 1)
    hit = []
    for it in items:
        mid = (it["top"] + it["bottom"]) / 2.0
        if not (top <= mid <= bottom):
            continue
        if it["x1"] < x0 or it["x0"] > x1:
            continue
        hit.append(it)
    # 只并"落款那种短行"：整行正文比章宽得多（实测 3 倍以上），并进来会
    # 把一整段正文变成图片（褡裢那份就这么翻过车）。一行宽度超过章宽 2.2 倍
    # 就说明这行不是落款，宁可让章边上切掉几个字，也不能吃掉正文。
    hit = [it for it in hit if (it["x1"] - it["x0"]) <= seal_w * 2.2][:3]
    for it in hit:
        x0, x1 = min(x0, it["x0"]), max(x1, it["x1"])
        top, bottom = min(top, it["top"]), max(bottom, it["bottom"])
    w, h = size
    return (max(int(x0) - pad, 0), max(int(top) - pad, 0), min(int(x1) + pad, w), min(int(bottom) + pad, h))
