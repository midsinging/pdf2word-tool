# -*- coding: utf-8 -*-
"""
扫描件表格重建（一期：**带框表格**）。

背景：扫描页只有像素，没有字符也没有矢量线，pdfplumber 的表格策略对它完全无效
（实测：字符 0 / 线 0 / 矩形 0 / 表格 0）。所以必须从图像里把网格找回来。

做法（不引入新依赖，cv2 与 OCR 本来就在包装里）：
    渲染图 -> 自适应二值化 -> 形态学抽出长横线与长竖线 -> 投影聚成网格坐标
    -> 把 OCR 文本块按中心点归格 -> 得到二维字符串数组 -> 复用 write_table 写出

边界（一期明确不做，做不好就降级，不假装成功）：
  - 只认**横平竖直的带框图**。轻微倾斜（>0.5°）会检测失败，此时返回原因，由上层
    退回"文字行 + 明确提示"。
  - 无框表格（纯文字对齐）不做 —— 需要识别模型，列入二期。
  - 合并单元格：全局网格线仍然存在，跨格文字按中心点落在一格，邻格留空 ——
    内容不丢，但"合并"关系不会还原。二期用模型或按线缺失推断。
  - 一个页面只重建**一张**表（通常一页也就一张）。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

import cv2
import numpy as np

# 网格合法性门槛（像素，按 2 倍渲染 ≈ 144dpi 标定）
MIN_CELL_W = 10
MIN_CELL_H = 8
MAX_COLS = 20   # 公文表格极少超过 20 列；超过多半是密集文字被误判成线
MAX_ROWS = 120
MIN_TABLE_W_RATIO = 0.20   # 表宽至少占页宽 20%，太小的当装饰框
MIN_TABLE_H_RATIO = 0.05
MIN_TEXT_ITEMS = 4         # 表内至少 4 个文本块，否则宁可不当表
MIN_FILL_RATIO = 0.25      # 非空格子占比下限（正常有数据的表）
# 空白表单（待填的汇总表）格子大多为空，格填充率只有 0.17，会被误杀。
# 改用"行/列覆盖率"：真表格的每一行、绝大多数列都有内容（实测 行 1.00 / 列 0.91），
# 而"密集文字被当成线"的假网格列覆盖只有 0.12。
MIN_ROW_COVERAGE = 0.60
MIN_COL_COVERAGE = 0.50
# 空白表单（待填的明细表）：整页只有表头有字，数据行一行都没填 ——
# 行覆盖率必然很低（实测 8 行 × 20 列、只有第 1 行有字，行覆盖 0.12 / 格填充 0.10），
# 会被上面的覆盖率判据误杀。区分"真空白表单"与"页面装饰框"看三点：
# 有字的行不超过前 2 行、列数 ≥4、表头那一行一半以上格子有字。
BLANK_FORM_HEADER_ROWS = 2
BLANK_FORM_MIN_COLS = 4
BLANK_FORM_MIN_ROWS = 3
MIN_HEADER_FILL = 0.50
# 倾角上限：实测 1.0° 仍能正确认出 8 列，2.0° 会把两列并成一列（7 列）、3.0° 彻底错乱。
# 所以 1.5° 以上一律拒绝 —— 宁可退回文字，也不给用户一张错表。
SKEW_LIMIT_DEG = 1.5
# 列宽规律性：倾斜导致两列合并时 max/median 会从 1.59 跳到 1.98，
# 用一个宽松阈值兜住"极端不均"，避免误伤真实表格里的宽备注列。
MAX_WIDTH_SPREAD = 2.4

# 合并单元格推断：相邻格之间的分隔线"没画"就是合并（扫描件没有矢量线，只能这么推）。
# 实测真实公文：合并区覆盖率 0.00、正常分隔线 1.00，阈值 0.5 两侧都离得很远。
MERGE_COVER = 0.5
MERGE_SEG_PAD = 4  # 线段两端内缩，避开格角的墨点

# 线检测核长（相对页面尺寸）
H_KERNEL_DIV = 30
V_KERNEL_DIV = 30
# 线投影峰值阈值：取最强线的比例（见 _project_positions 注释）
LINE_PEAK_RATIO = 0.22
# 一页最多认几张表（二期）：一页多表是真实存在的（附表 + 续表、正文表 + 落款表），
# 但再多必是误检 —— 红头文件的边框、花框常被拆成"多张"。
MAX_TABLES_PER_PAGE = 3


@dataclass
class Grid:
    """检测到的表格网格（像素坐标）。"""

    xs: List[int]
    ys: List[int]
    bbox: Tuple[float, float, float, float]  # x0, top, x1, bottom

    @property
    def cols(self) -> int:
        return max(len(self.xs) - 1, 0)

    @property
    def rows(self) -> int:
        return max(len(self.ys) - 1, 0)

    def area_ratio(self, width: int, height: int) -> float:
        x0, top, x1, bottom = self.bbox
        return (x1 - x0) * (bottom - top) / max(width * height, 1)

    def cell_of(self, cx: float, cy: float) -> Optional[Tuple[int, int]]:
        """按中心点定位 (row, col)；落在网格外返回 None。"""
        if not (self.xs[0] <= cx <= self.xs[-1] and self.ys[0] <= cy <= self.ys[-1]):
            return None
        col = max(i for i, x in enumerate(self.xs) if x <= cx)
        row = max(i for i, y in enumerate(self.ys) if y <= cy)
        col = min(col, self.cols - 1)
        row = min(row, self.rows - 1)
        return row, col


@dataclass
class TableResult:
    ok: bool
    reason: str = ""
    rows: List[List[str]] = field(default_factory=list)
    grid: Optional[Grid] = None
    consumed: int = 0
    skew_deg: float = 0.0
    # 页面**看起来有没有表**。没有的话失败不值得报给用户 ——
    # 否则每一页扫描件都会被报成"疑似表格未能重建"，提示就成了噪音。
    likely: bool = False
    # 合并单元格矩形 (r1, c1, r2, c2)，由线缺失推断，见 find_merged_rects
    merges: List[Tuple[int, int, int, int]] = field(default_factory=list)


def _to_gray(pil) -> np.ndarray:
    arr = np.asarray(pil.convert("L"))
    return arr


def _binarize(gray: np.ndarray) -> np.ndarray:
    """自适应阈值 + 反相：线条与文字为白（255）。"""
    return cv2.adaptiveThreshold(
        gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 25, 15
    )


def _project_positions(mask: np.ndarray, axis: int, min_len: int) -> List[int]:
    """
    把线掩膜投影成一维强度，超过阈值的连续段取中心作为一个坐标。

    axis=1 -> 横线（沿 x 投影到 y）；axis=0 -> 竖线（沿 y 投影到 x）。
    """
    proj = mask.sum(axis=axis) / 255.0
    if proj.size == 0 or proj.max() <= 0:
        return []
    # 阈值取最强线的 30%，不是 50%。表格外框是整幅最长的线，被文字打断的细线
    # 只有它的 0.33~0.48（实测 22 页名单表：26 道横线里 5 道强度在此区间），
    # 按 0.5 卡会把它们当噪声丢掉 → 每两行并成一行。
    # 多进来的短横线（下划线、装饰线）活不到最后：网格还要过"填充率/行列覆盖率"校验，
    # 不成立就整页退回文字输出，不会产出错表。
    thr = max(proj.max() * LINE_PEAK_RATIO, min_len)

    idx = np.where(proj > thr)[0]
    groups: List[List[int]] = []
    for i in idx:
        if groups and i - groups[-1][-1] <= 3:
            groups[-1].append(int(i))
        else:
            groups.append([int(i)])
    return [int(round(np.mean(g))) for g in groups]


def _line_masks(bw: np.ndarray) -> Tuple[np.ndarray, np.ndarray]:
    h, w = bw.shape[:2]
    hk = cv2.getStructuringElement(cv2.MORPH_RECT, (max(15, w // H_KERNEL_DIV), 1))
    vk = cv2.getStructuringElement(cv2.MORPH_RECT, (1, max(15, h // V_KERNEL_DIV)))
    horiz = cv2.morphologyEx(bw, cv2.MORPH_OPEN, hk, iterations=1)
    vert = cv2.morphologyEx(bw, cv2.MORPH_OPEN, vk, iterations=1)
    # 补断线：闭运算把被文字打断的线接上
    horiz = cv2.morphologyEx(horiz, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_RECT, (25, 1)))
    vert = cv2.morphologyEx(vert, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_RECT, (1, 25)))
    return horiz, vert


def estimate_skew(gray: np.ndarray) -> float:
    """估计页面主方向倾角（度）。用于给出可行动的失败原因，不做矫正。"""
    edges = cv2.Canny(gray, 60, 160)
    lines = cv2.HoughLinesP(
        edges, 1, np.pi / 180, threshold=120,
        minLineLength=max(gray.shape[1] // 4, 60), maxLineGap=8,
    )
    if lines is None:
        return 0.0
    # cv2 4.x 返回 (N,1,4)，5.x 返回 (N,4)，两种都要能解
    arr = np.asarray(lines)
    if arr.ndim == 3:
        arr = arr[:, 0, :]
    angles = []
    for x1, y1, x2, y2 in arr:
        if x2 == x1:
            continue
        ang = np.degrees(np.arctan2(y2 - y1, x2 - x1))
        if abs(ang) <= 15:  # 只看接近水平的线
            angles.append(ang)
    return float(np.median(angles)) if angles else 0.0


def count_lines(pil, gray: Optional[np.ndarray] = None) -> Tuple[int, int]:
    """只数横线与竖线各有多少条（不建网格）。用于判断页面是不是被旋转了 90°。"""
    gray = _to_gray(pil) if gray is None else gray
    h, w = gray.shape[:2]
    if w < 100 or h < 100:
        return 0, 0
    bw = _binarize(gray)
    horiz, vert = _line_masks(bw)
    ys = _project_positions(horiz, 1, min_len=max(30, w // 20))
    xs = _project_positions(vert, 0, min_len=max(30, h // 20))
    return len(ys), len(xs)


def repair_missing_lines(
    positions: Sequence[int],
    min_size: int,
    proj: Optional[np.ndarray] = None,
    min_strength: float = 0.0,
) -> List[int]:
    """
    按行（列）间距补齐漏检的线。

    背景：投影阈值取的是"最强线的一半"，表格底部整幅外框最强，比它弱的细线就漏了。
    实测 22 页名单表（26 道横线）：按 0.5×最强 只检出 21 道，漏的 5 道强度只有最强的
    0.33~0.48 —— 结果每两行并成一行。

    做法：以相邻间距的中位数作为标准行距 p，某一段间距接近 k·p（k≥2）就按等分插回 k-1 道。

    两道保险，防止把"本来就高的行"劈开：
      1. 传入 proj 时，先看该位置有没有墨迹（投影强度 < min_strength 就不补）。
         表头合并行有两行文字，高度是普通行的 2 倍，光看间距必然误判成"漏了一道线"
         —— 实测把散乱污汇总表 23 行补成了 24 行。没墨迹的位置就不该有线。
      2. 补出来的位置若确实无线，后续 find_merged_rects 会按"线缺失"判成合并再并回去。
    """
    if len(positions) < 3:
        return list(positions)
    p = float(np.median(np.diff(positions)))
    if p < min_size:
        return list(positions)
    out = [int(positions[0])]
    for i in range(len(positions) - 1):
        a, b = int(positions[i]), int(positions[i + 1])
        gap = b - a
        k = int(round(gap / p))
        if k >= 2 and abs(gap / p - k) <= 0.25 and gap >= min_size * k:
            step = gap / k
            for j in range(1, k):
                y = int(round(a + j * step))
                if proj is not None and min_strength > 0:
                    lo, hi = max(y - 1, 0), min(y + 2, len(proj))
                    if float(proj[lo:hi].max(initial=0.0)) < min_strength:
                        continue  # 该处无墨迹 = 合并行，不是漏线
                out.append(y)
        out.append(b)
    return out


def widths_look_merged(widths) -> bool:
    """
    列宽是否像"两列被并成一列"（倾斜/断线的典型产物）。

    判据要同时满足两条才算：最宽列超过中位数的 MAX_WIDTH_SPREAD 倍，
    且明显压过第二宽的列（>1.8 倍）。只满足第一条是真实表格的常态 ——
    公文表里序号列只有几十像素、名称列几百像素，实测 2.44 倍很正常；
    但那时第二宽列也在同一量级，不会被误判成"并列"。
    """
    arr = np.asarray(list(widths), dtype=float)
    if arr.size < 2:
        return False
    widest = float(arr.max())
    second = float(np.sort(arr)[-2])
    median_w = max(float(np.median(arr)), 1.0)
    return widest / median_w > MAX_WIDTH_SPREAD and widest / max(second, 1.0) > 1.8


def _squeeze(positions: Sequence[int], min_size: int) -> List[int]:
    """顺序合并挨得太近的坐标，保证每格不小于 min_size。"""
    out = [positions[0]]
    for p in positions[1:]:
        if p - out[-1] >= min_size:
            out.append(p)
    return out


def band_by_gap(ys: Sequence[int], min_gap: float, vert: Optional[np.ndarray] = None) -> List[List[int]]:
    """
    把横线坐标按"纵向大间隔"切成几段 —— 段与段之间是另一张表，不是行间空白。

    为什么需要：横竖投影都是**整页**求和，上下两张表会被算成同一条网格。
    实测（2026-12-06）：一张 8 列 6 行、一张 4 列 5 行、上下相隔 450px，
    检出的结果是一张 12 行 × 13 列的表 —— 两表被并成一张，列全错。

    只看间隔还不够：高表头块的行距可以是普通行的好几倍（实测散乱污 20 列表，
    表头那一段隔了 478px）。真正的分界要看**这段空白里有没有竖线穿过**：
    同一张表的竖线会从上到下贯穿，两张表之间是干净的空白。
    """
    ys = list(ys)
    if len(ys) < 4:
        return [ys]
    diffs = [ys[i + 1] - ys[i] for i in range(len(ys) - 1)]
    pitch = float(np.median(diffs))
    limit = max(min_gap, pitch * 3.0)

    def bridged(y0: int, y1: int) -> bool:
        """这段空白里有没有竖线贯穿（有 = 还是同一张表）。"""
        if vert is None or y1 <= y0:
            return False
        seg = vert[max(y0, 0):min(y1, vert.shape[0]), :]
        if seg.size == 0:
            return False
        return float((seg > 0).mean(axis=0).max()) > 0.5

    bands, cur = [], [ys[0]]
    for i, d in enumerate(diffs):
        if d > limit and not bridged(int(ys[i]), int(ys[i + 1])):
            bands.append(cur)
            cur = [ys[i + 1]]
        else:
            cur.append(ys[i + 1])
    bands.append(cur)
    # 太薄的一段并回邻段：表中间本来就可能有大行距，按间隔硬切会把一张表劈成两半，
    # 两边都凑不够行数，整页反而丢了表。
    # 实测：散乱污 8 行 × 20 列那张表就这么丢的（表 2 → 表 1）。
    merged: List[List[int]] = []
    for band in bands:
        if len(band) < 3 and merged:
            merged[-1] = merged[-1] + band
        else:
            merged.append(list(band))
    return [b for b in merged if len(b) >= 2]


def find_grids(pil, gray: Optional[np.ndarray] = None, max_tables: int = MAX_TABLES_PER_PAGE):
    """
    找这一页上的所有网格（二期：一页多表）。返回 (命中列表, 原因, 线数)。

    命中列表元素是 (Grid, 原因, (横线数, 竖线数))；一张都没找到时列表为空，
    原因沿用老口径（no_grid / grid_too_small / skewed…），提示语还能照旧报。
    """
    gray = _to_gray(pil) if gray is None else gray
    h, w = gray.shape[:2]
    if w < 300 or h < 200:
        return [], "image_too_small", (0, 0)

    bw = _binarize(gray)
    horiz, vert = _line_masks(bw)
    min_len_h = max(30, w // 20)
    min_len_v = max(30, h // 20)
    proj_h = horiz.sum(axis=1) / 255.0
    ys_all = _project_positions(horiz, 1, min_len=min_len_h)
    xs_all = _project_positions(vert, 0, min_len=min_len_v)
    line_counts = (len(ys_all), len(xs_all))

    if len(ys_all) < 3 or len(xs_all) < 3:
        skew = estimate_skew(gray)
        if abs(skew) > SKEW_LIMIT_DEG:
            return [], f"skewed({skew:.1f}deg)", line_counts
        return [], "no_grid", line_counts

    hits: List[Tuple[Grid, str, Tuple[int, int]]] = []
    first_reason = ""
    for band in band_by_gap(ys_all, MIN_CELL_H * 6, vert):
        band_ys = _squeeze(band, MIN_CELL_H)
        if len(band_ys) < 3:
            first_reason = first_reason or "grid_too_small"
            continue

        y0, y1 = int(band_ys[0]), int(band_ys[-1])
        # 列只在这一带的高度范围内求：另一张表的竖线不该算进这张表
        sub = vert[max(y0 - 2, 0):min(y1 + 3, h), :]
        xs = _project_positions(sub, 0, min_len=max(30, (y1 - y0) // 20))
        if len(xs) < 3:
            first_reason = first_reason or "grid_too_small"
            continue
        xs = _squeeze(xs, MIN_CELL_W)
        if len(xs) - 1 > MAX_COLS or len(band_ys) - 1 > MAX_ROWS:
            first_reason = first_reason or "grid_too_dense"
            continue

        band_ys = repair_missing_lines(band_ys, MIN_CELL_H, proj_h, float(min_len_h))
        bbox = (float(xs[0]), float(band_ys[0]), float(xs[-1]), float(band_ys[-1]))
        if (bbox[2] - bbox[0]) < w * MIN_TABLE_W_RATIO:
            first_reason = first_reason or "table_too_narrow"
            continue
        if (bbox[3] - bbox[1]) < h * MIN_TABLE_H_RATIO:
            first_reason = first_reason or "table_too_short"
            continue

        hits.append((Grid(xs=xs, ys=band_ys, bbox=bbox), "", line_counts))
        if len(hits) >= max_tables:
            break

    if not hits:
        return [], (first_reason or "grid_too_small"), line_counts
    return hits, "", line_counts


def detect_grid(pil, gray: Optional[np.ndarray] = None):
    """从图像里找网格。返回 (网格或 None, 失败原因, (横线数, 竖线数))。

    老接口，只要一张表。一页多表请用 find_grids（这里返回最靠上的那张）。
    """
    hits, reason, line_counts = find_grids(pil, gray, max_tables=1)
    if not hits:
        return None, reason, line_counts
    return hits[0][0], reason, line_counts


def find_merged_rects(horiz: np.ndarray, vert: np.ndarray, grid: "Grid") -> List[Tuple[int, int, int, int]]:
    """
    从横竖线掩膜的"线缺失"推断合并单元格。

    扫描件没有矢量表格线，合并关系只能靠"这格隔壁本来该有的分隔线没画"来推：
      竖线在某行内缺失 → 该行相邻两列合并（如「关停取缔数」横跨已/未 两列）
      横线在某列内缺失 → 该列相邻两行合并（如「序号」横跨上下两级表头）
    只报矩形：并查集算出的连通块必须恰好铺满包围盒，L 形/不规则形不猜（宁可不并）。
    """
    rows, cols = grid.rows, grid.cols
    if rows < 1 or cols < 1:
        return []
    parent = {(r, c): (r, c) for r in range(rows) for c in range(cols)}

    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    for c in range(1, cols):  # 竖线缺失 → 同行左右合并
        x = grid.xs[c]
        for r in range(rows):
            y0, y1 = grid.ys[r] + MERGE_SEG_PAD, grid.ys[r + 1] - MERGE_SEG_PAD
            if y1 <= y0:
                continue
            strip = vert[y0:y1, max(x - 2, 0):x + 3]
            cov = float((strip > 0).any(axis=1).mean())
            if cov < MERGE_COVER:
                union((r, c - 1), (r, c))
    for r in range(1, rows):  # 横线缺失 → 同列上下合并
        y = grid.ys[r]
        for c in range(cols):
            x0, x1 = grid.xs[c] + MERGE_SEG_PAD, grid.xs[c + 1] - MERGE_SEG_PAD
            if x1 <= x0:
                continue
            strip = horiz[max(y - 2, 0):y + 3, x0:x1]
            cov = float((strip > 0).any(axis=0).mean())
            if cov < MERGE_COVER:
                union((r - 1, c), (r, c))

    groups: Dict[Tuple[int, int], List[Tuple[int, int]]] = {}
    for r in range(rows):
        for c in range(cols):
            groups.setdefault(find((r, c)), []).append((r, c))
    rects = []
    for cells in groups.values():
        if len(cells) == 1:
            continue
        rs = [r for r, _ in cells]
        cs = [c for _, c in cells]
        r1, r2, c1, c2 = min(rs), max(rs), min(cs), max(cs)
        if len(cells) == (r2 - r1 + 1) * (c2 - c1 + 1):
            rects.append((r1, c1, r2, c2))
    rects.sort()
    return rects


def _absorbed_by_merge(merges, row: int, col_before: int, col_after: int) -> bool:
    """这一行的 col_before|col_after 分隔线是否被合并区吃掉（吃掉就不该切框）。"""
    for r1, c1, r2, c2 in merges or ():
        if r1 <= row <= r2 and c1 <= col_before and col_after <= c2:
            return True
    return False


def split_items_at_grid(items, grid: "Grid", merges=()):
    """
    把跨格的 OCR 框按真实网格线切开，文字按字符位置四舍五入分给各格。

    为什么必须切：一行表头被 OCR 读成一个框（「序县（市、」横跨序号列与县名列），
    不切就把两个格子的字挤进同一格 —— 这是"合并表头摊错"的直接来源。
    切分点取 round：实测 frac 1.24→「序」、1.91→「序号」、6.07→「已整合搬迁数」全对；
    合并区内的线不切（「关停取缔数」横跨两列，本来就是一个格子）。
    表外的标题/落款不切。
    """
    out = []
    for it in items:
        cx = (it["x0"] + it["x1"]) / 2
        cy = (it["top"] + it["bottom"]) / 2
        if not (grid.ys[0] <= cy <= grid.ys[-1] and grid.xs[0] <= cx <= grid.xs[-1]):
            out.append(it)
            continue
        row = max(i for i, y in enumerate(grid.ys) if y <= cy)
        row = min(row, grid.rows - 1)

        cuts = []  # (x 坐标, 列边界序号)
        for c in range(1, grid.cols):
            x = grid.xs[c]
            if it["x0"] + 1 < x < it["x1"] - 1 and not _absorbed_by_merge(merges, row, c - 1, c):
                cuts.append((x, c))
        if not cuts:
            out.append(it)
            continue

        text = it["text"]
        n = len(text)
        width = max(it["x1"] - it["x0"], 1e-6)
        bounds = [it["x0"]] + [x for x, _ in cuts] + [it["x1"]]
        idxs = [0]
        for x, _ in cuts:
            k = int(round((x - it["x0"]) / width * n))
            k = max(idxs[-1], min(k, n))
            idxs.append(k)
        idxs.append(n)
        for i in range(len(bounds) - 1):
            piece = text[idxs[i]:idxs[i + 1]]
            if not piece:
                continue
            out.append(
                {
                    **it,
                    "text": piece,
                    "x0": bounds[i],
                    "x1": bounds[i + 1],
                }
            )
    return out


def fill_cells(grid: Grid, items: Sequence[dict]) -> Tuple[List[List[str]], int]:
    """
    把 OCR 文本块按中心点填进格子。

    同一格里多个文本块按 (top, x0) 排序后拼接（中文不加空格）。
    弱框（weak=True，识别分 0.3~0.5 的小字：序号、单字表头）也要填 ——
    它们常是格子里的第二行（"”企业总"下面的"数"），只补空格会丢字。
    正文不收弱框（那是 _write_paragraphs 的事），表格照单全收。
    返回 (二维文本, 落在表内的文本块数)。
    """
    buckets: Dict[Tuple[int, int], List[dict]] = {}
    inside = 0
    for it in items:
        cx = (it["x0"] + it["x1"]) / 2
        cy = (it["top"] + it["bottom"]) / 2
        pos = grid.cell_of(cx, cy)
        if pos is None:
            continue
        inside += 1
        buckets.setdefault(pos, []).append(it)

    table = [["" for _ in range(grid.cols)] for _ in range(grid.rows)]
    for (row, col), cell_items in buckets.items():
        cell_items.sort(key=lambda d: (round(d["top"]), d["x0"]))
        table[row][col] = "".join(d["text"].strip() for d in cell_items).strip()
    return table, inside


def _rescue_empty_cells(pil, grid: "Grid", table, merges, cell_ocr) -> List[List[str]]:
    """
    空格子但有墨迹 -> 裁出来补识别（cell_ocr 由调用方提供）。

    为什么需要：整页检测会漏掉窄列里的小字/淡字。实测某明细表的序号「1」
    只有 43 个墨点，检测器连框都不给、整页识别读不到；裁出来放大 3 倍能读成「1」。
    只补空格子，不动已有内容；识别不出来就留空，不硬凑。合并区内的空格不补
    （文字都归在左上格），合并区本身是空的才补整块。
    """
    gray = _to_gray(pil)
    bw = _binarize(gray)
    covered = set()
    anchors = {}
    for r1, c1, r2, c2 in merges or ():
        anchors[(r1, c1)] = (r1, c1, r2, c2)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                if (r, c) != (r1, c1):
                    covered.add((r, c))

    w, h = pil.size
    for r in range(grid.rows):
        for c in range(grid.cols):
            if table[r][c] or (r, c) in covered:
                continue
            if (r, c) in anchors:
                r1, c1, r2, c2 = anchors[(r, c)]
                x0, x1 = int(grid.xs[c1]), int(grid.xs[c2 + 1])
                y0, y1 = int(grid.ys[r1]), int(grid.ys[r2 + 1])
            else:
                x0, x1 = int(grid.xs[c]), int(grid.xs[c + 1])
                y0, y1 = int(grid.ys[r]), int(grid.ys[r + 1])
            ink = bw[y0 + 3:y1 - 3, x0 + 3:x1 - 3]
            if ink.size == 0 or int((ink > 0).sum()) < 12:
                continue
            crop = pil.crop((max(x0 - 2, 0), max(y0 - 2, 0), min(x1 + 2, w), min(y1 + 2, h)))
            text = (cell_ocr(crop) or "").strip()
            if text:
                table[r][c] = text
    return table


def drop_thin_empty_rows(grid: "Grid", items: Sequence[dict]) -> "Grid":
    """
    去掉"又矮又空"的行——多检出一道线造成的假行。

    2026-12-06 实测：22 页名单表里 4 页多出一行，位置在表格中部，整行 5 个格子全空，
    高度只有正常行的六成 —— 因为它下面所有行整体下移一格，逐格比对时错位看起来像"差 30 格"。
    判据三条同时成立才删：格高 < 0.6×行高中位数、带内没有任何文字块、删完还剩 3 道线以上。
    待填空白表单不受影响：那种表是"有格无字"，但格高正常。
    """
    ys = list(grid.ys)
    if len(ys) < 4 or not items:
        return grid

    heights = [ys[i + 1] - ys[i] for i in range(len(ys) - 1)]
    med = float(np.median(heights))
    if med <= 0:
        return grid
    centers = [(it["top"] + it["bottom"]) / 2.0 for it in items if it.get("top") is not None]

    keep = [ys[0]]
    for i in range(1, len(ys) - 1):
        band_lo, band_hi = ys[i], ys[i + 1]
        thin = (band_hi - band_lo) < med * 0.6
        empty = not any(band_lo <= c <= band_hi for c in centers)
        if thin and empty and len(ys) - len(keep) > 3:
            continue  # 这道线是假的，连它带的窄行一起丢掉
        keep.append(ys[i])
    keep.append(ys[-1])
    if len(keep) == len(ys):
        return grid
    return Grid(xs=grid.xs, ys=keep, bbox=(grid.bbox[0], float(keep[0]), grid.bbox[2], float(keep[-1])))


def rebuild_table(pil, items: Sequence[dict], cell_ocr=None, grid: Optional["Grid"] = None) -> TableResult:
    """
    扫描页表格重建入口。

    返回 TableResult：ok=False 时 reason 可直接翻译成给用户看的话，
    上层据此退回"文字行输出"。绝不抛异常打断整页转换。
    """
    if len(items) < MIN_TEXT_ITEMS:
        return TableResult(ok=False, reason="too_few_text")

    try:
        gray = _to_gray(pil)
        skew = estimate_skew(gray)
        if grid is not None:
            # 一页多表：网格由 find_grids 先算好传进来，这里只负责填格
            reason, h_lines, v_lines = "", 0, 0
        else:
            grid, reason, (h_lines, v_lines) = detect_grid(pil, gray)
        if grid is None:
            # "这页像不像有表"：实测非表格扫描页的竖线 ≤2 条（D 7 横 2 竖、F 4 横 0 竖），
            # 真表格扫描页是 30 横 9 竖。只有横竖都有 3 条以上才值得报"疑似表格"。
            likely = (h_lines >= 3 and v_lines >= 3) or abs(skew) >= SKEW_LIMIT_DEG
            if reason == "grid_too_dense":
                likely = False  # 网格密到不可能，是噪声，不是"用户有表没转成"
            return TableResult(ok=False, reason=reason, skew_deg=skew, likely=likely)

        # 倾斜到一定程度时，形态学会把跨列的横线切碎、把两列并成一列：
        # 实测 2° 会产出 7 列（少一列）却"看起来像成功"，这种必须拦。
        if abs(skew) >= SKEW_LIMIT_DEG:
            return TableResult(
                ok=False, reason=f"skewed({skew:.1f}deg)", grid=grid, skew_deg=skew, likely=True
            )

        # 列宽极不均不能单独作为否决理由。
        # 2026-12-06 实测：22 页名单表（序号｜名称｜地址｜负责人｜电话）序号列只有 52px、
        # 名称列 349px，max/median = 2.44 刚过 2.4 的老阈值 → 整页被判 grid_irregular，
        # 12 页表全部退回散段输出。真实公文表的窄序号列、宽备注列是常态。
        # 真正要拦的是"倾斜把两列并成一列"：那种情况最宽列会明显压过第二宽列。
        if widths_look_merged(np.diff(grid.xs)):
            return TableResult(
                ok=False, reason="grid_irregular", grid=grid, skew_deg=skew,
                likely=False,  # 结构本身已不可信，报出去只会让用户困惑
            )

        # 合并单元格：先从线缺失推断，再按"真实存在的线"切跨格框，最后填格。
        # 顺序不能反 —— 切框要先知道哪些线是合并区内部的假线。
        # 多检出的假线会留下"又矮又空"的行，先剔掉，否则下面所有行整体错位一格。
        grid = drop_thin_empty_rows(grid, items)
        bw = _binarize(gray)
        horiz, vert = _line_masks(bw)
        merges = find_merged_rects(horiz, vert, grid)
        items = split_items_at_grid(items, grid, merges)
        table, inside = fill_cells(grid, items)
        table = _apply_merges(table, merges)
        if cell_ocr is not None:
            table = _rescue_empty_cells(pil, grid, table, merges, cell_ocr)

        cells = grid.rows * grid.cols
        filled = sum(1 for row in table for c in row if c)
        fill_ratio = filled / max(cells, 1)
        row_cov = sum(1 for row in table if any(c for c in row)) / max(grid.rows, 1)
        col_cov = sum(
            1 for j in range(grid.cols) if any(table[i][j] for i in range(grid.rows))
        ) / max(grid.cols, 1)
        structural = row_cov >= MIN_ROW_COVERAGE and col_cov >= MIN_COL_COVERAGE

        # 空白表单：只有表头有字，其余行全空。这类表（待填的明细表、报表模板）
        # 结构是可信的，只是没人填过，不该判成"不是表格"。
        filled_rows = [i for i, row in enumerate(table) if any(c for c in row)]
        header_fill = sum(1 for c in table[0] if c) / max(grid.cols, 1)
        blank_form = (
            grid.cols >= BLANK_FORM_MIN_COLS
            and grid.rows >= BLANK_FORM_MIN_ROWS
            and all(i < BLANK_FORM_HEADER_ROWS for i in filled_rows)
            and header_fill >= MIN_HEADER_FILL
        )

        if inside < MIN_TEXT_ITEMS:
            # 格子里几乎没字：多半是页边装饰框（红头文件的边框就是这样），不报给用户
            return TableResult(
                ok=False, reason="few_text_in_grid", grid=grid, likely=False, consumed=inside
            )
        if fill_ratio < MIN_FILL_RATIO and not (structural and inside >= 8) and not blank_form:
            return TableResult(
                ok=False, reason=f"low_fill({fill_ratio:.2f})", grid=grid,
                likely=inside >= MIN_TEXT_ITEMS * 2, consumed=inside,
            )

        # 全空的行/列不可信，直接判不成立（常见于页面边框被当成网格）
        if grid.cols < 2 or grid.rows < 2:
            return TableResult(ok=False, reason="grid_too_small", grid=grid, likely=False)

        return TableResult(
            ok=True,
            rows=table,
            grid=grid,
            consumed=inside,
            skew_deg=skew,
            merges=merges,
        )
    except Exception as exc:  # 任何意外都不许打断整页
        return TableResult(ok=False, reason=f"error:{type(exc).__name__}")


def _apply_merges(table: List[List[str]], merges) -> List[List[str]]:
    """合并区的文字归到左上格，其余格留空（写出时再真正合并单元格）。"""
    for r1, c1, r2, c2 in merges or ():
        parts = []
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                if table[r][c]:
                    parts.append(table[r][c])
                table[r][c] = ""
        table[r1][c1] = "".join(parts)
    return table
