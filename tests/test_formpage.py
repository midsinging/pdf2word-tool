# -*- coding: utf-8 -*-
"""表单页处理（补识别漏检行 / 表单行归属）的单测。

这些判据都建立在"检测器会整块漏框、但单行识别器读得出来"这个实测事实上，
所以单测用构造的合成图，不去依赖真实样本。
"""

import unittest

import numpy as np

from pdf2word.core import formpage as F


def _line_img(y, h=120, w=600, x_from=60, x_to=520, thick=3):
    """造一张只有一条黑横线的"文字行"占位图（不够像字，只用来测行带切分）。"""
    img = np.full((h, w), 255, dtype=np.uint8)
    img[y:y + thick, x_from:x_to] = 0
    return img


class TestInkBands(unittest.TestCase):
    def test_单行带(self):
        img = _line_img(40)
        bands = F.ink_bands(img)
        self.assertEqual(len(bands), 1)
        self.assertAlmostEqual(bands[0][0], 40, delta=1)

    def test_两行分开成两条带(self):
        img = np.full((120, 600), 255, dtype=np.uint8)
        img[20:24, 60:520] = 0
        img[70:74, 60:520] = 0
        bands = F.ink_bands(img)
        self.assertEqual(len(bands), 2)

    def test_噪点不算一带(self):
        img = np.full((120, 600), 255, dtype=np.uint8)
        img[0:2, 0:2] = 0
        self.assertLessEqual(len(F.ink_bands(img)), 1)


class TestSplitBand(unittest.TestCase):
    def test_多行带按行芯切开(self):
        img = np.full((120, 600), 255, dtype=np.uint8)
        for y in (20, 60, 100):
            img[y:y + 14, 60:520] = 0
        parts = F.split_band(img, 0, 120, line_h=30)
        self.assertEqual(len(parts), 3)
        for a, b in parts:
            self.assertGreater(b - a, 10)

    def test_单行带不切(self):
        img = _line_img(40)
        parts = F.split_band(img, 0, 120, line_h=90)
        self.assertEqual(parts, [(0, 120)])


class TestCovered(unittest.TestCase):
    def test_已覆盖不重复补(self):
        band = (100, 130)
        items = [{"top": 102, "bottom": 128, "x0": 0, "x1": 10, "text": "x"}]
        self.assertTrue(F._covered(band, items))

    def test_错开的带不算覆盖(self):
        band = (100, 130)
        items = [{"top": 10, "bottom": 40, "x0": 0, "x1": 10, "text": "x"}]
        self.assertFalse(F._covered(band, items))

    def test_表格区不补(self):
        self.assertTrue(F._in_box((100, 130), [(0, 50, 100, 200)]))


class TestFormJoin(unittest.TestCase):
    def _line(self, text, x0, top, bottom, size=16.5):
        return {"text": text, "x0": x0, "x1": x0 + 300, "top": top, "bottom": bottom,
                "size": size, "h_px": bottom - top}

    def test_答案行并回标签行(self):
        lines = [
            self._line("（1）内墙：【涂料×】【壁纸×】【_×】；", 560, 100, 126),
            self._line("内墙：石膏抹灰砂浆平面", 596, 130, 156),
        ]
        self.assertEqual(len(F.join_form_answers(lines, 1684)[0]), 1)
        out, joined = F.join_form_answers(lines, 1684)
        self.assertEqual(joined, 1)
        self.assertEqual(len(out), 1)
        self.assertIn("石膏抹灰", out[0]["text"])

    def test_普通段落不并(self):
        lines = [
            self._line("为贯彻落实市政府常务会议关于整治会议精神，严防反弹", 208, 100, 130),
            self._line("要求通知如下：", 145, 134, 164),
        ]
        out, joined = F.join_form_answers(lines, 1684)
        self.assertEqual(joined, 0)
        self.assertEqual(len(out), 2)

    def test_答案行过长不并(self):
        lines = [
            self._line("（1）内墙：【涂料×】【壁纸×】：", 560, 100, 126),
            self._line("这是一段明显超过四十个字的长文字说明用来验证长度闸门是不是真的在起作用而不是摆设啊朋友", 596, 130, 156),
        ]
        _, joined = F.join_form_answers(lines, 1684)
        self.assertEqual(joined, 0)

    def test_非表单页(self):
        lines = [self._line("这是一段普通正文，没有勾选框。", 100, 100, 130)]
        self.assertFalse(F.is_form_page(lines))


class TestSlope(unittest.TestCase):
    def test_水平带斜率为零(self):
        img = np.full((40, 600), 255, dtype=np.uint8)
        img[15:30, 100:500] = 0
        self.assertAlmostEqual(F._band_slope(img), 0.0, places=3)

    def test_斜带斜率不为零(self):
        img = np.full((80, 600), 255, dtype=np.uint8)
        for x in range(100, 500):
            y = 30 + int((x - 100) * 0.05)
            img[y:y + 10, x] = 0
        self.assertGreater(abs(F._band_slope(img)), 0.01)


if __name__ == "__main__":
    unittest.main()
