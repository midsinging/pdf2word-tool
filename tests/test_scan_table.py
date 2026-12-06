# -*- coding: utf-8 -*-
"""扫描件表格重建测试（一期：带框表格）。

样本用 cv2 现画：白底 + 横竖线，不依赖任何外部图片，
所以判据是确定的——"画了几行几列，就得认出几行几列"。
"""

from __future__ import annotations

import unittest

import cv2
import numpy as np
from PIL import Image

from pdf2word.core.scan_table import (
    count_lines,
    detect_grid,
    estimate_skew,
    fill_cells,
    rebuild_table,
)

W, H = 1200, 1600
X0, Y0 = 100, 120
COL_W, ROW_H = 130, 60
COLS, ROWS = 8, 10


def _grid_image(cols=COLS, rows=ROWS, skew_deg=0.0) -> Image.Image:
    img = np.full((H, W), 255, dtype=np.uint8)
    for c in range(cols + 1):
        x = X0 + c * COL_W
        cv2.line(img, (x, Y0), (x, Y0 + rows * ROW_H), 0, 2)
    for r in range(rows + 1):
        y = Y0 + r * ROW_H
        cv2.line(img, (X0, y), (X0 + cols * COL_W, y), 0, 2)
    if skew_deg:
        m = cv2.getRotationMatrix2D((W / 2, H / 2), skew_deg, 1.0)
        img = cv2.warpAffine(img, m, (W, H), borderValue=255)
    return Image.fromarray(img)


def _items(rows=ROWS, cols=COLS):
    """在每个格子里放一个文本块，居中。"""
    out = []
    for r in range(rows):
        for c in range(cols):
            cx = X0 + c * COL_W + COL_W / 2
            cy = Y0 + r * ROW_H + ROW_H / 2
            out.append(
                {
                    "text": f"r{r}c{c}",
                    "score": 0.95,
                    "x0": cx - 30,
                    "x1": cx + 30,
                    "top": cy - 12,
                    "bottom": cy + 12,
                }
            )
    return out


class DetectGridTest(unittest.TestCase):
    def test_grid_shape(self):
        grid, reason, counts = detect_grid(_grid_image())
        self.assertIsNotNone(grid, msg=reason)
        self.assertEqual(grid.cols, COLS)
        self.assertEqual(grid.rows, ROWS)
        self.assertEqual(counts, (ROWS + 1, COLS + 1))

    def test_blank_page_has_no_grid(self):
        blank = Image.fromarray(np.full((H, W), 255, dtype=np.uint8))
        grid, reason, _ = detect_grid(blank)
        self.assertIsNone(grid)
        self.assertEqual(reason, "no_grid")

    def test_skew_is_reported(self):
        img = _grid_image(skew_deg=3.0)
        grid, reason, _ = detect_grid(img)
        # 3 度倾斜要么认不出网格、要么认出来是错的；两种都必须给出"倾斜"信号
        self.assertGreater(abs(estimate_skew(np.asarray(img.convert("L")))), 1.5)

    def test_dense_text_is_not_a_table(self):
        """密集文字被形态学当成线，是实测过的假网格来源（F 红头公文两页）。"""
        img = np.full((H, W), 255, dtype=np.uint8)
        for r in range(60):
            cv2.line(img, (80, 60 + r * 25), (1100, 60 + r * 25), 0, 1)
        pil = Image.fromarray(img)
        result = rebuild_table(pil, _items())
        self.assertFalse(result.ok)


class FillCellsTest(unittest.TestCase):
    def test_text_lands_in_right_cells(self):
        grid, _, _ = detect_grid(_grid_image())
        table, inside = fill_cells(grid, _items())
        self.assertEqual(inside, ROWS * COLS)
        self.assertEqual(table[0][0], "r0c0")
        self.assertEqual(table[ROWS - 1][COLS - 1], f"r{ROWS - 1}c{COLS - 1}")

    def test_multiple_items_in_one_cell_are_joined(self):
        grid, _, _ = detect_grid(_grid_image())
        cx, cy = 100 + 65, 120 + 30
        items = [
            {"text": "第一个", "score": 1, "x0": cx - 40, "x1": cx - 5, "top": cy - 10, "bottom": cy + 10},
            {"text": "第二个", "score": 1, "x0": cx + 5, "x1": cx + 40, "top": cy - 10, "bottom": cy + 10},
        ]
        table, inside = fill_cells(grid, items)
        self.assertEqual(inside, 2)
        self.assertEqual(table[0][0], "第一个第二个")

    def test_item_center_keeps_merged_content_in_one_cell(self):
        """合并单元格：跨格文字按中心点落在左格，右格留空 —— 内容不丢，关系不还原。"""
        grid, _, _ = detect_grid(_grid_image())
        cx = 100 + 65 + 30  # 骑在两列交界附近但偏左
        item = [{"text": "合并格内容", "score": 1, "x0": cx - 60, "x1": cx + 20, "top": 130, "bottom": 160}]
        table, _ = fill_cells(grid, item)
        self.assertEqual(table[0][0], "合并格内容")
        self.assertEqual(table[0][1], "")


class RebuildTableTest(unittest.TestCase):
    def test_bordered_table_is_rebuilt(self):
        result = rebuild_table(_grid_image(), _items())
        self.assertTrue(result.ok, msg=result.reason)
        self.assertEqual(len(result.rows), ROWS)
        self.assertEqual(len(result.rows[0]), COLS)
        self.assertEqual(result.consumed, ROWS * COLS)
        self.assertFalse(result.likely and not result.ok)

    def test_too_few_text_is_skipped_silently(self):
        result = rebuild_table(_grid_image(), _items()[:2])
        self.assertFalse(result.ok)
        self.assertEqual(result.reason, "too_few_text")
        self.assertFalse(result.likely, msg="文字太少不该惊动用户")

    def test_blank_page_is_not_likely_table(self):
        blank = Image.fromarray(np.full((H, W), 255, dtype=np.uint8))
        result = rebuild_table(blank, _items())
        self.assertFalse(result.ok)
        self.assertFalse(result.likely)

    def test_skewed_table_is_refused_with_likely_flag(self):
        result = rebuild_table(_grid_image(skew_deg=3.0), _items())
        self.assertFalse(result.ok)
        self.assertTrue(result.likely, msg="看得出是表，只是歪了 —— 要提示用户")
        self.assertIn("skewed", result.reason)

    def test_empty_image_does_not_raise(self):
        tiny = Image.new("L", (50, 50), 255)
        result = rebuild_table(tiny, _items())
        self.assertFalse(result.ok)
        self.assertEqual(result.reason, "image_too_small")


if __name__ == "__main__":
    unittest.main()


class RotationDetectionTest(unittest.TestCase):
    """
    真实场景：横排表格被竖着扫进竖版页面（一份旋转扫描的公文第 5 页
    实测 12 横 / 24 竖），必须先转正才谈得上重建。
    这里只测"方向可被行数判断"，方向选择本身依赖 OCR，见 scanpage._probe_angle。
    """

    def test_line_counts_swap_after_rotate(self):
        upright = _grid_image()
        h_u, v_u = count_lines(upright)
        self.assertGreater(h_u, v_u, msg="正常表格：横线应多于竖线")

        sideways = upright.rotate(-90, expand=True)
        h_s, v_s = count_lines(sideways)
        self.assertGreater(v_s, h_s, msg="旋转 90° 后：竖线应多于横线")

    def test_blank_page_has_no_lines(self):
        blank = Image.fromarray(np.full((H, W), 255, dtype=np.uint8))
        self.assertEqual(count_lines(blank), (0, 0))


class LineRepairTest(unittest.TestCase):
    """
    2026-12-06：细线漏检导致并行。

    实测 22 页名单表（26 道横线）：投影阈值按"最强线的一半"卡，只检出 21 道，
    每两行并成一行（25 行 -> 20 行）。改成 0.3 倍 + 按行距补线后为 25 行。
    """

    def test_missing_line_is_inserted_by_pitch(self):
        from pdf2word.core.scan_table import repair_missing_lines

        lines = [100, 160, 220, 340, 400]  # 220→340 之间缺一道（行距 60）
        out = repair_missing_lines(lines, 8)
        self.assertEqual(out, [100, 160, 220, 280, 340, 400])

    def test_even_spacing_untouched(self):
        from pdf2word.core.scan_table import repair_missing_lines

        lines = [100, 160, 220, 280]
        self.assertEqual(repair_missing_lines(lines, 8), lines)

    def test_short_input_untouched(self):
        from pdf2word.core.scan_table import repair_missing_lines

        self.assertEqual(repair_missing_lines([100, 160], 8), [100, 160])

    def test_width_spread_tolerates_narrow_index_column(self):
        from pdf2word.core.scan_table import widths_look_merged

        # 名单表实测列宽：序号 52 / 名称 349 / 地址 255 / 负责人 96 / 电话 143
        self.assertFalse(widths_look_merged([52, 349, 255, 96, 143]))

    def test_width_spread_detects_merged_column(self):
        from pdf2word.core.scan_table import widths_look_merged

        # 两列被并成一列：最宽 400 明显压过第二宽 120，且是中位数的 3 倍以上
        self.assertTrue(widths_look_merged([110, 120, 115, 400, 118]))


class ThinEmptyRowTest(unittest.TestCase):
    """2026-12-06：多检出一道线会留下"又矮又空"的行，下面所有行整体错位一格。"""

    @staticmethod
    def _grid():
        from pdf2word.core.scan_table import Grid

        # 正常行高 54；第 3 段只有 20 高（假线造成）
        ys = [100, 154, 208, 228, 282, 336, 390]
        return Grid(xs=[100, 400, 700], ys=ys, bbox=(100.0, 100.0, 700.0, 390.0))

    def _item(self, top):
        return {"top": top, "bottom": top + 30}

    def test_thin_empty_band_removed(self):
        from pdf2word.core.scan_table import drop_thin_empty_rows

        items = [self._item(y) for y in (110, 165, 240, 290, 345)]
        out = drop_thin_empty_rows(self._grid(), items)
        self.assertEqual(len(out.ys), 6, msg="假线所在的那道应被剔除")

    def test_thin_band_with_text_kept(self):
        from pdf2word.core.scan_table import drop_thin_empty_rows

        items = [self._item(y) for y in (110, 165, 212, 240, 290, 345)]
        out = drop_thin_empty_rows(self._grid(), items)
        self.assertEqual(len(out.ys), 7, msg="格里有字就是真行，不能删")


class DeskewTest(unittest.TestCase):
    """
    2026-12-06 二期：歪页不再是"一拒了之"。

    原先 >1.5° 直接拒绝（实测 2° 会把两列并成一列）。现在先测倾角、把整页转正，
    再找表 —— 转正后同一张表必须回到 8 列。
    """

    @staticmethod
    def _skewed_image(deg: float):
        from pdf2word.core.scan_table import _to_gray
        import cv2

        img = _grid_image(cols=8, rows=6)
        arr = np.asarray(img.convert("L"))
        h, w = arr.shape[:2]
        m = cv2.getRotationMatrix2D((w / 2.0, h / 2.0), deg, 1.0)
        out = cv2.warpAffine(arr, m, (w, h), flags=cv2.INTER_CUBIC,
                             borderMode=cv2.BORDER_CONSTANT, borderValue=255)
        return Image.fromarray(out), _to_gray(Image.fromarray(out))

    def test_skew_detected_and_repaired(self):
        from pdf2word.core.scan_table import estimate_skew
        from pdf2word.core.scanpage import deskew_page

        pil, gray = self._skewed_image(2.0)
        skew = estimate_skew(gray)
        self.assertGreater(abs(skew), 1.5, msg="2° 应当测出来")

        fixed, _items, applied = deskew_page(pil, [], skew)
        gray2 = np.asarray(fixed.convert("L"))
        self.assertLess(abs(estimate_skew(gray2)), 0.6, msg=f"转正后残余倾角应接近 0（apply={applied}）")

    def test_deskew_moves_item_boxes(self):
        from pdf2word.core.scanpage import deskew_page

        pil, _gray = self._skewed_image(2.0)
        items = [{"text": "甲", "x0": 200.0, "x1": 260.0, "top": 300.0, "bottom": 330.0}]
        fixed, moved, _ = deskew_page(pil, items, 2.0)
        self.assertEqual(len(moved), 1)
        self.assertGreater(fixed.size[0], 0)
        # 坐标必须落在新画布内，且宽度基本保持（不是被裁掉）
        self.assertGreater(moved[0]["x1"] - moved[0]["x0"], 40)
        self.assertLessEqual(moved[0]["x1"], fixed.size[0])
        self.assertLessEqual(moved[0]["bottom"], fixed.size[1])


class MultiTablePageTest(unittest.TestCase):
    """2026-12-06 二期：一页多表（原先只重建第一张，其余当文字）。"""

    @staticmethod
    def _two_tables():
        """白底画上下两张带框表，每格塞一个文本块。"""
        img = np.full((1700, 1200, 3), 255, dtype=np.uint8)
        items = []

        def draw(x0, y0, cols, rows, cw, rh):
            for c in range(cols + 1):
                cv2.line(img, (x0 + c * cw, y0), (x0 + c * cw, y0 + rows * rh), (0, 0, 0), 3)
            for r in range(rows + 1):
                cv2.line(img, (x0, y0 + r * rh), (x0 + cols * cw, y0 + r * rh), (0, 0, 0), 3)
            for r in range(rows):
                for c in range(cols):
                    items.append({
                        "text": f"{r}{c}",
                        "score": 0.95,
                        "x0": x0 + c * cw + 12.0,
                        "x1": x0 + (c + 1) * cw - 12.0,
                        "top": y0 + r * rh + 12.0,
                        "bottom": y0 + (r + 1) * rh - 12.0,
                    })

        draw(100, 120, 8, 6, 130, 55)    # 上表：8 列 6 行
        draw(150, 900, 4, 5, 220, 55)    # 下表：4 列 5 行（列位置与上表错开）
        return Image.fromarray(img), items

    def test_two_tables_rebuilt_on_one_page(self):
        from pdf2word.core.pipeline import new_stats
        from pdf2word.core.scanpage import scan_page_items

        pil, items = self._two_tables()
        stats = new_stats()
        out = scan_page_items(pil, items, stats)
        tables = [x for x in out if x["kind"] == "table"]
        self.assertEqual(len(tables), 2, msg="一页两张表都要重建")
        self.assertEqual((len(tables[0]["rows"]), len(tables[0]["rows"][0])), (6, 8))
        self.assertEqual((len(tables[1]["rows"]), len(tables[1]["rows"][0])), (5, 4))
        self.assertEqual(stats["scan_tables"], 2)


class TextOnlyModeTest(unittest.TestCase):
    """2026-12-06 二期：转换模式选项（仅提取文字）—— 不找表，也不报"表格失败"。"""

    def test_scan_text_mode_skips_table_rebuild(self):
        from pdf2word.core.pipeline import new_stats
        from pdf2word.core.scanpage import scan_page_items

        pil, items = MultiTablePageTest._two_tables()
        stats = new_stats()
        out = scan_page_items(pil, items, stats, mode="text")
        self.assertEqual([x for x in out if x["kind"] == "table"], [], msg="文字模式不许出表")
        self.assertEqual(stats["scan_tables"], 0)
        self.assertGreater(len([x for x in out if x["kind"] == "para"]), 0)

    def test_text_page_mode_never_searches_tables(self):
        from pdf2word.core import textpage
        from pdf2word.core.pipeline import new_stats

        class _FakePage:
            width, height = 595.0, 842.0

            def extract_words(self, **_kw):
                return [
                    {"text": "甲乙", "x0": 70.0, "x1": 120.0, "top": 100.0, "bottom": 112.0,
                     "fontname": "SimSun", "size": 10.5, "non_stroking_color": None},
                    {"text": "丙丁", "x0": 70.0, "x1": 120.0, "top": 130.0, "bottom": 142.0,
                     "fontname": "SimSun", "size": 10.5, "non_stroking_color": None},
                ]

        def _boom(*_a, **_kw):
            raise AssertionError("文字模式不该去找表")

        original = textpage.find_tables_robust
        textpage.find_tables_robust = _boom
        try:
            stats = new_stats()
            items = textpage.text_page_items(_FakePage(), stats, mode="text")
        finally:
            textpage.find_tables_robust = original
        self.assertEqual([x for x in items if x["kind"] == "table"], [])
