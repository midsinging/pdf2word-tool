# -*- coding: utf-8 -*-
"""
扫描件版式推断：字号、加粗/字体、对齐方式。

为什么单独一个模块：这三件事都是从**不完美的 OCR 框**里猜版式，
判据要能单测、要被注释解释清楚。混在 scanpage 里改一次炸一片。

原则（与手册第 7 节一致）：判据宁可保守，猜错比不猜更糟 ——
对齐猜错会把整段正文排到右边，用户还得挨个改回来。
"""

from __future__ import annotations

import re

# 汉字 em 框与 OCR 行高的关系。
# 实测依据（2026-12-06，桌面「测试文件」7 份 81 页）：公文正文（三号 16pt）
# 在 2 倍渲染下 OCR 行高 30~32px → 16 / (31/2) = 0.94。
# 这个系数只影响绝对字号，所有阈值都按"相对正文"比较，所以偏一点不会翻车。
GLYPH_BOX_RATIO = 0.94

# 行高换算出的字号抖动很大（同一段正文可能 15.5/16/16.5 三种），
# 归一到 0.5pt 后仍会有毛刺，所以要向"本页正文基准字号"吸附。
BODY_HEIGHT_TOL = 0.12   # 行高与正文中位数差 12% 以内 → 算正文
# 红头这类大字下面常压着一条红杠/“文件”字样，OCR 会把它们并进同一个框，
# 框高虚高（实测散乱污红头 103px，而 35pt 字本该 66px）→ 只影响字号估计，封顶 2.4 倍正文高。
MAX_LINE_HEIGHT_RATIO = 2.4
SIZE_SNAP_TOL = 2.0      # 与正文基准差这么点以内，一律算正文（实测正文行高 29~34px 会跳到 15.5/16.5/17.5 三档）

# 标题判据：字号比正文大 12% 以上，且不是整行长文（整行的是加粗正文/通栏说明）
TITLE_SCALE = 1.12
TITLE_LINE_MAX = 0.92    # 行长 / 正文宽

# 黑体/加粗判据（只对汉字占比高的行启用，避免英文行误判）：
# 实测正文行墨密度 0.17~0.22，黑体一级标题 0.298，加粗标题 0.30~0.36。
# OCR 框里夹英文字母的行天然墨密度低（试卷 0.08~0.13），所以先看汉字占比。
CJK_RATIO_MIN = 0.6
CJK_INK_MIN = 0.25

# 对齐判据以"本页正文左右边界"为基准，不再用固定比例乘页宽：
# 旧实现用 x0 > 0.18*页宽 判右对齐，遇到横版合同页（文字区只占页宽一半）
# 就把 343 段正文全排到右边（2026-12-06 实测）。基准换成正文边界后，
# "离左边多远"只在正文宽度内比较，横竖版都不受影响。
CENTER_TOL = 0.10        # 左右留白差 ≤ 正文宽 10% → 居中
SIDE_MIN = 0.12          # 右对齐：距正文左边界不足 12% 的不算右对齐
CENTER_SIDE_MIN = 0.20   # 居中：两侧留白都要够大，否则是挂缩进的列表续行（实测附件第 2 行 0.18 被误判居中）
RIGHT_TOL = 0.06         # 右端离正文右边界 6% 以内 → 右对齐
NARROW_PAGE_RATIO = 0.70 # 正文区不足页宽这个比例，认为边界估计失准，退回极值
CENTER_LINE_MAX = 0.86   # 居中的行不该是整行满宽（满宽居中与左对齐肉眼无差，但合并判据会误伤）

_CJK = re.compile(r"[\u4e00-\u9fff]")
_WS = re.compile(r"\s+")

# 字体：加粗/标题用黑体，正文用宋体，西文统一 Times New Roman（与 WPS 一致）
FONT_BODY = "SimSun"
FONT_HEAD = "SimHei"


def norm_text(text: str) -> str:
    """去掉所有空白，用于"两个段落是不是同一段"的判断。"""
    return _WS.sub("", text or "")


def cjk_ratio(text: str) -> float:
    """汉字占非空白字符的比例。"""
    t = norm_text(text)
    if not t:
        return 0.0
    return len(_CJK.findall(t)) / len(t)


def pt_from_height(height_px: float, scale: float) -> float:
    """
    OCR 行高（像素）→ 字号（pt），归一到 0.5pt。

    行高取该行所有块的**中位数**，不取极值：一行里混着数字、括号、
    引号时框高会被最高的那个撑大（实测同一段正文 29~34px 乱跳）。
    """
    if height_px <= 0 or scale <= 0:
        return 10.5
    pt = height_px / (scale * GLYPH_BOX_RATIO)
    return max(6.0, min(60.0, round(pt * 2) / 2))


def body_size(sizes) -> float:
    """本页正文基准字号 = 各行长高度的中位数（标题行少，不占多数）。"""
    vals = sorted(s for s in sizes if s > 0)
    if not vals:
        return 10.5
    n = len(vals)
    if n % 2:
        return vals[n // 2]
    # 偶数个取中间两档的**较小值**：正文占多数，偏小的一侧更可能是正文
    return round((vals[n // 2 - 1] + vals[n // 2]) / 2 * 2) / 2


def snap_size(pt: float, body: float) -> float:
    """离正文基准很近的字号，一律吸附到正文 —— 防止 OCR 行高抖动造出 15.5/16/16.5。"""
    if abs(pt - body) <= SIZE_SNAP_TOL:
        return body
    return pt


def snap_by_height(h_px: float, body_h_px: float, body_pt: float, scale: float) -> float:
    """
    按**行高比例**吸附：与正文行高差 12% 以内算正文，否则按行高换算。

    为什么不用绝对差（snap_size）：同一段正文在不同页的 OCR 行高会在 21~28px 之间跳，
    换成绝对值就是 9/10/11.5/13.5/14 五档字号（购房合同实测），一份合同看起来字号乱跳。
    正文行高是同一页里最稳的量，按比例判"是不是正文"才不受字号绝对值影响。
    """
    if body_h_px <= 0:
        return pt_from_height(h_px, scale)
    if abs(h_px - body_h_px) <= body_h_px * BODY_HEIGHT_TOL:
        return body_pt
    return pt_from_height(h_px, scale)


def ink_ratio(gray, x0: float, x1: float, top: float, bottom: float) -> float:
    """
    行内墨密度（黑像素占框面积的比例）。

    用来区分"黑体/加粗"与普通宋体：同样字号下黑体笔画更粗、横竖一样粗，
    墨密度实测 0.25~0.36；宋体正文 0.17~0.22。
    只作辅助判据（见 is_heavy），单独用它会把密集小字判成加粗。
    """
    if gray is None:
        return 0.0
    try:
        h, w = gray.shape[:2]
        xa, xb = max(int(x0), 0), min(int(x1), w)
        ya, yb = max(int(top), 0), min(int(bottom), h)
        crop = gray[ya:yb, xa:xb]
        if crop.size < 20:
            return 0.0
        return float((crop < 140).mean())
    except Exception:
        return 0.0


def is_heavy(text: str, ink: float, pt: float, body: float, line_frac: float) -> bool:
    """
    这一行要不要按"黑体/加粗"写出。两条路，任一成立即可：

      1. 明显比正文大、又不是通栏长文 → 标题（公文标题、红头本身就是加粗的）；
      2. 汉字为主、墨密度够高、字号不小于正文 → 黑体小标题（"一、…"这种）。

    为什么加"汉字占比"和"不是通栏"两道闸：试卷这种中英混排页，
    英文行墨密度天然只有 0.08~0.13，不加闸会把整页判成加粗；
    通栏满宽的行多半是正文，加粗了整篇都变粗体，反而更糟。
    """
    if pt >= body * TITLE_SCALE and line_frac < TITLE_LINE_MAX:
        return True
    if cjk_ratio(text) >= CJK_RATIO_MIN and ink >= CJK_INK_MIN and pt >= body * 0.9:
        return line_frac < TITLE_LINE_MAX
    return False


def face_for(heavy: bool) -> str:
    """字体：加粗/标题走黑体，正文走宋体。"""
    return FONT_HEAD if heavy else FONT_BODY


def page_margins(items, img_w: float):
    """
    估本页正文的左右边界（像素）。

    用 10% / 90% 分位而不是最小/最大：个别跑到页边的页眉页码、装订线阴影
    会把边界撑到页边，正文区就没了。分位太少（页上只有几行）时退回极值。
    """
    xs0 = sorted(float(it["x0"]) for it in items)
    xs1 = sorted(float(it["x1"]) for it in items)
    if not xs0:
        return 0.0, float(img_w or 1)
    left = _percentile(xs0, 0.10)
    right = _percentile(xs1, 0.90)
    # 分位在稀疏页上会失准：实测"附件"页只有 6 行，右边界被判到 861px，
    # 结果一条居中的短行被算成右对齐。正文区明显窄于纸面时，退回极值。
    if right - left < (img_w or 1) * NARROW_PAGE_RATIO:
        left, right = xs0[0], xs1[-1]
    if right <= left:
        return 0.0, float(img_w or 1)
    return left, right


def _percentile(sorted_vals, q: float) -> float:
    if not sorted_vals:
        return 0.0
    k = int(round((len(sorted_vals) - 1) * q))
    return float(sorted_vals[max(0, min(k, len(sorted_vals) - 1))])


def classify_align(x0: float, x1: float, left: float, right: float, big_line: bool = False) -> str:
    """
    按"行在本页正文区里的位置"判对齐：left / center / right。

    与旧实现的区别：基准是正文边界（left/right），不是页面宽度。
    这样横版页（文字区只占页宽一半）与竖版页用同一套阈值。
    """
    width = max(right - left, 1.0)
    lg = max(x0 - left, 0.0)
    rg = max(right - x1, 0.0)
    line_w = min(x1, right) - max(x0, left)
    if line_w <= 0:
        return "left"
    frac = line_w / width

    # 红头这类通栏大字是居中的，但几乎占满正文宽，按"短行才居中"会被判成左对齐；
    # 字号明显大于正文的行放宽满宽上限（大字满宽+左右对称 = 居中，肉眼可辨）。
    # 大字（红头）通栏居中：左右留白几乎相等，但不满足"离边至少 12%"，
    # 因为字大到几乎铺满正文宽。只判对称 + 够宽。
    if big_line and frac >= 0.5 and abs(lg - rg) <= CENTER_TOL * 1.4 * width:
        return "center"

    if (
        frac < CENTER_LINE_MAX
        and lg >= CENTER_SIDE_MIN * width
        and rg >= CENTER_SIDE_MIN * width
        and abs(lg - rg) <= CENTER_TOL * width
    ):
        return "center"
    if rg <= RIGHT_TOL * width and lg >= SIDE_MIN * width:
        return "right"
    return "left"


def polish_paragraphs(paras, size_tol: float = 1.5):
    """
    页内段落收尾：去掉"同一段被识别了两遍"的重复。

    实测两种形态（2026-12-06）：
      - 红头被整行识别一次、又被拆成左右两半各识别一次 → 相邻两段文本相同；
      - 标题的上一行（含两个发文机关名）与下一行拆开的名字重复 → 一段是另一段的子串。
    两种都只留**更长的那一段**（信息更全），记一次 dedup 供提示语报数。
    """
    out = []
    dropped = 0
    for p in paras:
        if out:
            a, b = norm_text(out[-1].get("text")), norm_text(p.get("text"))
            same_size = abs(out[-1].get("size", 0) - p.get("size", 0)) <= size_tol
            if same_size and len(a) >= 4 and a == b:
                dropped += 1
                continue
            if (
                same_size
                and len(a) >= 6
                and len(b) >= 6
                and (a in b or b in a)
            ):
                if len(b) > len(a):
                    out[-1] = p
                dropped += 1
                continue
        out.append(p)
    return out, dropped
