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

# 线检测核长（相对页面尺寸）
H_KERNEL_DIV = 30
V_KERNEL_DIV = 30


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
    thr = max(proj.max() * 0.5, min_len)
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


def detect_grid(pil, gray: Optional[np.ndarray] = None):
    """从图像里找网格。返回 (网格或 None, 失败原因, (横线数, 竖线数))。"""
    gray = _to_gray(pil) if gray is None else gray
    h, w = gray.shape[:2]
    if w < 300 or h < 200:
        return None, "image_too_small", (0, 0)

    bw = _binarize(gray)
    horiz, vert = _line_masks(bw)
    ys = _project_positions(horiz, 1, min_len=max(30, w // 20))
    xs = _project_positions(vert, 0, min_len=max(30, h // 20))
    line_counts = (len(ys), len(xs))

    if len(ys) < 3 or len(xs) < 3:
        skew = estimate_skew(gray)
        if abs(skew) > SKEW_LIMIT_DEG:
            return None, f"skewed({skew:.1f}deg)", line_counts
        return None, "no_grid", line_counts

    if len(xs) - 1 > MAX_COLS or len(ys) - 1 > MAX_ROWS:
        return None, "grid_too_dense", line_counts

    # 去掉过窄/过矮的格：顺序合并相邻坐标，保底格宽高
    def _squeeze(positions: Sequence[int], min_size: int) -> List[int]:
        out = [positions[0]]
        for p in positions[1:]:
            if p - out[-1] >= min_size:
                out.append(p)
        return out

    xs = _squeeze(xs, MIN_CELL_W)
    ys = _squeeze(ys, MIN_CELL_H)
    if len(xs) < 3 or len(ys) < 3:
        return None, "grid_too_small", line_counts

    bbox = (float(xs[0]), float(ys[0]), float(xs[-1]), float(ys[-1]))
    grid = Grid(xs=xs, ys=ys, bbox=bbox)

    if (bbox[2] - bbox[0]) < w * MIN_TABLE_W_RATIO:
        return None, "table_too_narrow", line_counts
    if (bbox[3] - bbox[1]) < h * MIN_TABLE_H_RATIO:
        return None, "table_too_short", line_counts

    return grid, "", line_counts


def fill_cells(grid: Grid, items: Sequence[dict]) -> Tuple[List[List[str]], int]:
    """
    把 OCR 文本块按中心点填进格子。

    同一格里多个文本块按 (top, x0) 排序后拼接（中文不加空格）。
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


def rebuild_table(pil, items: Sequence[dict]) -> TableResult:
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

        widths = np.diff(grid.xs)
        if len(widths) and widths.max() / max(np.median(widths), 1) > MAX_WIDTH_SPREAD:
            return TableResult(
                ok=False, reason="grid_irregular", grid=grid, skew_deg=skew,
                likely=False,  # 结构本身已不可信，报出去只会让用户困惑
            )

        table, inside = fill_cells(grid, items)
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
        )
    except Exception as exc:  # 任何意外都不许打断整页
        return TableResult(ok=False, reason=f"error:{type(exc).__name__}")
