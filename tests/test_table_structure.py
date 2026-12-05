# -*- coding: utf-8 -*-
"""
表格结构层测试：合并单元格推断、跨格切框、空格子补识别、全文 Sheet 写出。

这三件事都是 2026-12-05 对照 WPS 转换效果补的（合并表头、窄列小字丢失、
正文不进 Excel）。判据全部用构造数据钉死，不依赖 OCR 与真实样本。
"""

from __future__ import annotations

import unittest

import numpy as np
from PIL import Image, ImageDraw

from pdf2word.core.layout import should_merge
from pdf2word.core.scan_table import (
    Grid,
    _apply_merges,
    _rescue_empty_cells,
    fill_cells,
    find_merged_rects,
    split_items_at_grid,
)
from pdf2word.core.scanpage import _clean_edges, _override_items
from pdf2word.core.xlsx_writer import new_workbook, write_document_sheet

H, W = 200, 300
XS = [10, 60, 110, 260]  # 3 列
YS = [10, 50, 90, 180]  # 3 行


def _grid() -> Grid:
    return Grid(xs=list(XS), ys=list(YS), bbox=(XS[0], YS[0], XS[-1], YS[-1]))


def _masks(missing_v=(), missing_h=()):
    """
    画满格线的掩膜，然后抠掉指定线段。

    missing_v: (行, 列边界) —— 该行的竖线段不画（横向合并）
    missing_h: (行边界, 列) —— 该列的横线段不画（纵向合并）
    """
    vert = np.zeros((H, W), np.uint8)
    horiz = np.zeros((H, W), np.uint8)
    for c, x in enumerate(XS):
        for r in range(len(YS) - 1):
            if (r, c) in missing_v:
                continue
            vert[YS[r]:YS[r + 1], x] = 255
    for r, y in enumerate(YS):
        for c in range(len(XS) - 1):
            if (r, c) in missing_h:
                continue
            horiz[y, XS[c]:XS[c + 1]] = 255
    return horiz, vert


def _item(text, x0, x1, top, bottom, weak=False):
    return {"text": text, "score": 0.9, "x0": x0, "x1": x1, "top": top, "bottom": bottom, "weak": weak}


class FindMergedRectsTest(unittest.TestCase):
    def test_full_grid_has_no_merges(self):
        horiz, vert = _masks()
        self.assertEqual(find_merged_rects(horiz, vert, _grid()), [])

    def test_missing_vertical_line_merges_columns(self):
        horiz, vert = _masks(missing_v=[(1, 2)])  # 第 1 行的 c1|c2 边界没画
        self.assertEqual(find_merged_rects(horiz, vert, _grid()), [(1, 1, 1, 2)])

    def test_missing_horizontal_line_merges_rows(self):
        horiz, vert = _masks(missing_h=[(1, 0)])  # 第 1 条横线在 c0 列没画
        self.assertEqual(find_merged_rects(horiz, vert, _grid()), [(0, 0, 1, 0)])

    def test_two_separate_column_spans(self):
        # 汇总表的「序号」「县名」两列各自跨两行 -> 两个独立的纵向合并
        horiz, vert = _masks(missing_h=[(1, 0), (1, 1)])
        self.assertEqual(find_merged_rects(horiz, vert, _grid()), [(0, 0, 1, 0), (0, 1, 1, 1)])

    def test_irregular_shape_is_not_reported(self):
        """L 形连通块不猜矩形 —— 宁可不并。"""
        # (0,0)-(0,1) 横并、(0,1)-(1,1) 纵并 -> 三格 L 形，包围盒是 2x2 但缺一角
        horiz, vert = _masks(missing_v=[(0, 1)], missing_h=[(1, 1)])
        self.assertEqual(find_merged_rects(horiz, vert, _grid()), [])


class SplitItemsTest(unittest.TestCase):
    """切框用两列小网格（xs=[0,50,200]），切分点按真实公文标定过的比例复现。"""

    G = Grid(xs=[0, 50, 200], ys=[0, 100, 200], bbox=(0, 0, 200, 200))

    def test_crossing_box_is_split(self):
        """「序县（市、」横跨两列：切分点 1.24 字 -> 取 1，左格只留「序」。"""
        it = _item("序县（市、", 10, 171, 20, 40)  # (50-10)/161*5 = 1.24
        out = split_items_at_grid([it], self.G)
        self.assertEqual([o["text"] for o in out], ["序", "县（市、"])
        self.assertEqual((out[0]["x0"], out[0]["x1"]), (10, 50))
        self.assertEqual((out[1]["x0"], out[1]["x1"]), (50, 171))

    def test_round_boundary_gives_full_first_char(self):
        """切分点 1.90 字 -> 取 2：「序号」整个归左格。"""
        it = _item("序号区)名", 10, 115, 20, 40)  # (50-10)/105*5 = 1.90
        out = split_items_at_grid([it], self.G)
        self.assertEqual([o["text"] for o in out], ["序号", "区)名"])

    def test_no_split_inside_merge_region(self):
        """合并区内的线是假线，「关停取缔数」必须保持整块。"""
        it = _item("关停取缔数", 10, 100, 20, 40)  # 跨 50
        out = split_items_at_grid([it], self.G, merges=[(0, 0, 0, 1)])
        self.assertEqual([o["text"] for o in out], ["关停取缔数"])

    def test_outside_grid_is_untouched(self):
        it = _item("附件1", 10, 90, 210, 230)  # 在网格外（底部）
        self.assertEqual(split_items_at_grid([it], self.G), [it])


class ApplyMergesTest(unittest.TestCase):
    def test_text_moves_to_anchor(self):
        table = [["序", "县（市、"], ["号", "区)"]]
        out = _apply_merges(table, [(0, 0, 1, 0), (0, 1, 1, 1)])
        self.assertEqual(out[0], ["序号", "县（市、区)"])
        self.assertEqual(out[1], ["", ""])

    def test_multi_column_group(self):
        table = [["关停取缔数", ""], ["已关停取缔数", "未关停取缔数"]]
        out = _apply_merges(table, [(0, 0, 0, 1)])
        self.assertEqual(out[0], ["关停取缔数", ""])
        self.assertEqual(out[1], ["已关停取缔数", "未关停取缔数"])


class RescueEmptyCellsTest(unittest.TestCase):
    def _pil(self, ink_cell=(1, 0)):
        img = Image.new("L", (W, H), 255)
        draw = ImageDraw.Draw(img)
        for x in XS:
            draw.line([(x, YS[0]), (x, YS[-1])], fill=0, width=2)
        for y in YS:
            draw.line([(XS[0], y), (XS[-1], y)], fill=0, width=2)
        r, c = ink_cell
        # 在格子正中画一笔"墨迹"，模拟被检测漏掉的淡字
        cx = (XS[c] + XS[c + 1]) // 2
        cy = (YS[r] + YS[r + 1]) // 2
        draw.line([(cx, cy - 8), (cx, cy + 8)], fill=40, width=3)
        return img

    def test_empty_inky_cell_is_rescued(self):
        grid = _grid()
        table = [["" for _ in range(grid.cols)] for _ in range(grid.rows)]
        calls = []

        def fake_ocr(crop):
            calls.append(crop.size)
            return "1"

        out = _rescue_empty_cells(self._pil((1, 0)), grid, table, [], fake_ocr)
        self.assertEqual(out[1][0], "1")
        self.assertEqual(len(calls), 1, "只补有墨迹的空格")

    def test_filled_cell_is_not_touched(self):
        grid = _grid()
        table = [["" for _ in range(grid.cols)] for _ in range(grid.rows)]
        table[1][0] = "已有"

        def fake_ocr(_crop):
            raise AssertionError("不该对有内容的格子补识别")

        out = _rescue_empty_cells(self._pil((1, 0)), grid, table, [], fake_ocr)
        self.assertEqual(out[1][0], "已有")

    def test_merge_sub_cells_are_skipped(self):
        """合并区的文字归左上格，子格不补识别（补了就是重复内容）。"""
        grid = _grid()
        table = [["" for _ in range(grid.cols)] for _ in range(grid.rows)]
        calls = []

        def fake_ocr(_crop):
            calls.append(1)
            return "X"

        out = _rescue_empty_cells(self._pil((1, 0)), grid, table, [(1, 0, 1, 1)], fake_ocr)
        # (1,0) 是合并区锚点：空 -> 整块补识别；(1,1) 是子格 -> 跳过
        self.assertEqual(out[1][0], "X")
        self.assertEqual(out[1][1], "")
        self.assertEqual(len(calls), 1)


class CleanEdgesTest(unittest.TestCase):
    def test_junk_prefix_is_stripped(self):
        self.assertEqual(_clean_edges("#品"), "品")
        self.assertEqual(_clean_edges(".邢台市"), "邢台市")

    def test_numbers_are_kept(self):
        self.assertEqual(_clean_edges("2026年10月19日"), "2026年10月19日")
        self.assertEqual(_clean_edges("zfys2020381@163.com"), "zfys2020381@163.com")

    def test_pure_junk_becomes_empty(self):
        self.assertEqual(_clean_edges("@#"), "")


class OverrideItemsTest(unittest.TestCase):
    def test_rescue_result_wins_over_garbled(self):
        base = [_item("邢台市生态境保护委宽会办公室", 10, 200, 10, 30)]
        extra = [_item("邢台市生态环境保护委员会办公室", 10, 210, 8, 32)]
        out = _override_items(base, extra)
        self.assertEqual([it["text"] for it in out], ["邢台市生态环境保护委员会办公室"])

    def test_non_overlapping_items_coexist(self):
        base = [_item("附件1", 10, 60, 10, 30)]
        extra = [_item("2026年10月19日", 200, 320, 10, 30)]
        out = _override_items(base, extra)
        self.assertEqual(len(out), 2)


class ParagraphFarIndentTest(unittest.TestCase):
    def test_issuer_line_is_not_merged_into_previous(self):
        """
        真 bug 回归：附件清单行右端 0.86（达到"续行"判据），
        会把缩进 130px 的落款单位名并成一段 —— 落款必须独立成行。
        """
        prev = {
            "text": "2.邢台市“散乱污”企业深度排查整治情况明细表",
            "x0": 326, "x1": 1024, "top": 584, "bottom": 619,
            "size": 10.5, "align": "left", "bold": False, "color": None,
        }
        cur = {
            "text": "邢台市生态环境保护委员会办公室",
            "x0": 457, "x1": 987, "top": 761, "bottom": 805,
            "size": 10.5, "align": "left", "bold": False, "color": None,
        }
        ok, reason = should_merge(prev, cur, 1186, is_ocr=True)
        self.assertFalse(ok)
        self.assertTrue(reason.startswith("cur_far_indent"))

    def test_wrapped_line_still_merges(self):
        prev = {"text": "这是一行写满右边距的文字内容", "x0": 70, "x1": 1024,
                "top": 100, "bottom": 130, "size": 10.5, "align": "left", "bold": False, "color": None}
        cur = {"text": "接着往下写的内容", "x0": 70, "x1": 500,
               "top": 140, "bottom": 170, "size": 10.5, "align": "left", "bold": False, "color": None}
        ok, _ = should_merge(prev, cur, 1186, is_ocr=True)
        self.assertTrue(ok)


class DocumentSheetTest(unittest.TestCase):
    def test_stream_written_in_order_with_merges(self):
        wb = new_workbook()
        stream = [
            {"kind": "para", "para": {"text": "红头：某某办公室"}, "y": 0},
            {"kind": "title", "text": "附件1", "y": 10},
            {
                "kind": "table",
                "rows": [["序号", "名称", ""], ["1", "甲", "乙"]],
                "merges": [(0, 1, 0, 2)],
                "y": 20,
            },
            {"kind": "para", "para": {"text": "落款：某某办公室"}, "y": 99},
        ]
        ws = write_document_sheet(wb, "全文", stream)
        values = {
            (r, c): ws.cell(row=r, column=c).value
            for r in range(1, ws.max_row + 1)
            for c in range(1, 4)
            if ws.cell(row=r, column=c).value is not None
        }
        self.assertEqual(values[(1, 1)], "红头：某某办公室")
        self.assertEqual(values[(2, 1)], "附件1")
        # 标题与表格之间留一行空行：表格从第 4 行起
        self.assertEqual(values[(4, 1)], "序号")
        self.assertEqual(values[(4, 2)], "名称")
        self.assertEqual(values[(5, 2)], "甲")
        self.assertIn("落款：某某办公室", values.values())
        # 合并区：名称跨后两列（表格首行在第 4 行）
        merged = {str(r) for r in ws.merged_cells.ranges}
        self.assertIn("B4:C4", merged)

    def test_table_rows_are_written_even_without_para(self):
        wb = new_workbook()
        ws = write_document_sheet(
            wb, "全文", [{"kind": "table", "rows": [["A", "B"], ["1", "2"]], "merges": None, "y": 0}]
        )
        self.assertEqual(ws.cell(row=1, column=1).value, "A")
        self.assertEqual(ws.cell(row=2, column=2).value, 2)  # 纯数字转成数值


if __name__ == "__main__":
    unittest.main()
