# -*- coding: utf-8 -*-
"""
扫描页转正判据 + 空白表单判据的测试。

为什么单独一个文件：这两条判据是 2026-12-05 那轮改的（原判据只看"竖线是否多于横线"，
把一张列多行少的明细表漏掉了）。判据本身依赖 OCR 结果，所以这里用构造出来的文本块
直接喂给 _orient，不跑模型——跑得快、结论确定。
"""

from __future__ import annotations

import unittest
from unittest import mock

import numpy as np
from PIL import Image

from pdf2word.core import scanpage
from pdf2word.core.scan_table import rebuild_table

W, H = 400, 800  # 竖版"页面"


def _image(size=(W, H)) -> Image.Image:
    return Image.fromarray(np.full((size[1], size[0]), 255, dtype=np.uint8))


def _items_wide(n: int = 8):
    """横排文本块：宽 300、高 20 → 宽高比 15。"""
    return [
        {
            "text": "横排的一行字",
            "score": 0.9,
            "x0": 40,
            "x1": 340,
            "top": 40 + i * 40,
            "bottom": 60 + i * 40,
        }
        for i in range(n)
    ]


def _items_tall(n: int = 8):
    """躺倒的文本块：宽 12、高 300 → 宽高比 0.04（一个字一根竖条）。"""
    return [
        {
            "text": "竖条",
            "score": 0.6,
            "x0": 100 + i * 30,
            "x1": 112 + i * 30,
            "top": 60,
            "bottom": 360,
        }
        for i in range(n)
    ]


class MedianAspectTest(unittest.TestCase):
    def test_wide_blocks_are_horizontal(self):
        self.assertGreater(scanpage._median_aspect(_items_wide()), 5.0)

    def test_tall_blocks_are_sideways(self):
        self.assertLess(scanpage._median_aspect(_items_tall()), 0.5)

    def test_empty_items(self):
        self.assertEqual(scanpage._median_aspect([]), 0.0)

    def test_degenerate_box_is_skipped(self):
        """高度为 0 的块（OCR 偶发）不能让中位数变成 inf。"""
        items = [{"text": "x", "x0": 0, "x1": 10, "top": 5, "bottom": 5}] + _items_wide(3)
        self.assertGreater(scanpage._median_aspect(items), 5.0)


class RotateItems180Test(unittest.TestCase):
    def test_coordinates_are_flipped(self):
        items = [{"text": "a", "score": 1, "x0": 10, "x1": 30, "top": 40, "bottom": 60}]
        out = scanpage._rotate_items_180((100, 200), items)
        self.assertEqual((out[0]["x0"], out[0]["x1"]), (70, 90))
        self.assertEqual((out[0]["top"], out[0]["bottom"]), (140, 160))

    def test_text_and_score_are_kept(self):
        items = [{"text": "序号", "score": 0.88, "x0": 0, "x1": 10, "top": 0, "bottom": 5}]
        out = scanpage._rotate_items_180((50, 50), items)
        self.assertEqual(out[0]["text"], "序号")
        self.assertEqual(out[0]["score"], 0.88)


class OrientTest(unittest.TestCase):
    """_orient 的两步判据：宽高比主判据 + 转后确认，方向靠行方向分类器。"""

    def _run(self, aspect_after, flip):
        """按"旋转后返回什么块"来控制分支，不跑 OCR。"""

        def fake_ocr(pil):
            return _items_tall() if aspect_after is None else aspect_after

        with mock.patch.object(scanpage, "_ocr_items", side_effect=fake_ocr), mock.patch.object(
            scanpage, "_flip_ratio", return_value=flip
        ), mock.patch.object(scanpage, "_looks_sideways_by_lines", return_value=False):
            return scanpage._orient(_image())

    def test_upright_page_is_left_alone(self):
        pil, items, angle = self._run(_items_wide(), flip=0.0)
        self.assertEqual(angle, 0)
        self.assertEqual(pil.size, (W, H))
        self.assertEqual(len(items), 8)

    def test_sideways_page_is_rotated(self):
        calls = {"n": 0}

        def fake_ocr(pil_):
            calls["n"] += 1
            return _items_tall() if calls["n"] == 1 else _items_wide()

        with mock.patch.object(scanpage, "_ocr_items", side_effect=fake_ocr), mock.patch.object(
            scanpage, "_flip_ratio", return_value=0.0
        ), mock.patch.object(scanpage, "_looks_sideways_by_lines", return_value=False):
            pil2, items2, angle2 = scanpage._orient(_image())
        self.assertEqual(angle2, -90)
        self.assertEqual(pil2.size, (H, W), msg="转 90° 后宽高互换")
        self.assertGreater(scanpage._median_aspect(items2), 5.0)

    def test_upside_down_after_rotation_is_flipped_again(self):
        calls = {"n": 0}

        def fake_ocr(pil_):
            calls["n"] += 1
            return _items_tall() if calls["n"] == 1 else _items_wide()

        with mock.patch.object(scanpage, "_ocr_items", side_effect=fake_ocr), mock.patch.object(
            scanpage, "_flip_ratio", return_value=0.95
        ), mock.patch.object(scanpage, "_looks_sideways_by_lines", return_value=False):
            pil, items, angle = scanpage._orient(_image())
        self.assertEqual(angle, 90, msg="净旋转 +90")
        self.assertEqual(pil.size, (H, W))
        # 坐标翻转后，原来在上方的第一块应落到下方
        self.assertGreater(items[0]["top"], pil.size[1] // 2)

    def test_rotation_is_rejected_when_it_makes_things_worse(self):
        """正常竖排页面（块本来就是窄的）不能被转倒 —— 宁可不转。"""
        calls = {"n": 0}

        def fake_ocr(pil_):
            calls["n"] += 1
            return _items_tall()

        with mock.patch.object(scanpage, "_ocr_items", side_effect=fake_ocr), mock.patch.object(
            scanpage, "_flip_ratio", return_value=0.0
        ), mock.patch.object(scanpage, "_looks_sideways_by_lines", return_value=False):
            pil, _, angle = scanpage._orient(_image())
        self.assertEqual(angle, 0)
        self.assertEqual(pil.size, (W, H))

    def test_line_rule_still_triggers_rotation(self):
        """块太少（宽高比没统计意义）时，仍要靠"竖线多于横线"兜底。"""
        calls = {"n": 0}

        def fake_ocr(pil_):
            calls["n"] += 1
            return [] if calls["n"] == 1 else _items_wide()

        with mock.patch.object(scanpage, "_ocr_items", side_effect=fake_ocr), mock.patch.object(
            scanpage, "_flip_ratio", return_value=0.0
        ), mock.patch.object(scanpage, "_looks_sideways_by_lines", return_value=True):
            pil, _, angle = scanpage._orient(_image())
        self.assertEqual(angle, -90)
        self.assertEqual(pil.size, (H, W))


class BlankFormTest(unittest.TestCase):
    """
    空白表单：只有表头有字、数据行全空。判据若只看"行覆盖率"，
    整张待填的明细表会被判成"不是表格"（真实公文实测 8 行 × 20 列，行覆盖 0.12）。
    """

    COLS, ROWS = 8, 10
    COL_W, ROW_H = 130, 60
    X0, Y0 = 100, 120

    def _image(self):
        import cv2

        img = np.full((self.ROWS * self.ROW_H + 240, self.COLS * self.COL_W + 200), 255, np.uint8)
        for c in range(self.COLS + 1):
            x = self.X0 + c * self.COL_W
            cv2.line(img, (x, self.Y0), (x, self.Y0 + self.ROWS * self.ROW_H), 0, 2)
        for r in range(self.ROWS + 1):
            y = self.Y0 + r * self.ROW_H
            cv2.line(img, (self.X0, y), (self.X0 + self.COLS * self.COL_W, y), 0, 2)
        return Image.fromarray(img)

    def _items(self, cells):
        out = []
        for c in cells:
            cx = self.X0 + c * self.COL_W + self.COL_W / 2
            cy = self.Y0 + self.ROW_H / 2
            out.append(
                {"text": "表头", "score": 0.9, "x0": cx - 30, "x1": cx + 30, "top": cy - 12, "bottom": cy + 12}
            )
        return out

    def test_header_only_form_is_rebuilt(self):
        result = rebuild_table(self._image(), self._items(range(self.COLS)))
        self.assertTrue(result.ok, msg=result.reason)
        self.assertEqual(result.grid.rows, self.ROWS)
        self.assertEqual(result.grid.cols, self.COLS)
        self.assertTrue(all(c == "" for row in result.rows[1:] for c in row))

    def test_sparse_frame_is_still_rejected(self):
        """页面装饰框：一两个格子有字，不算空白表单。"""
        result = rebuild_table(self._image(), self._items([0, 1]))
        self.assertFalse(result.ok)
        self.assertNotEqual(result.reason, "")

    def test_form_with_data_still_passes(self):
        """正常有数据的表不能被新规则改判。"""
        items = []
        for r in range(self.ROWS):
            for c in range(self.COLS):
                cx = self.X0 + c * self.COL_W + self.COL_W / 2
                cy = self.Y0 + r * self.ROW_H + self.ROW_H / 2
                items.append(
                    {"text": f"{r}{c}", "score": 0.9, "x0": cx - 30, "x1": cx + 30, "top": cy - 12, "bottom": cy + 12}
                )
        result = rebuild_table(self._image(), items)
        self.assertTrue(result.ok, msg=result.reason)


if __name__ == "__main__":
    unittest.main()
