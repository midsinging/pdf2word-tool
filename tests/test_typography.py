# -*- coding: utf-8 -*-
"""版式推断（字号/加粗/字体/对齐/去重）的单测。

判据都是"从 OCR 框猜版式"，所以每条规则都必须能用构造数据证明边界在哪：
改阈值时先看这里的用例，别只跑真实样本（真实样本不会告诉你边界）。
"""

import unittest

from pdf2word.core import typography as T


class TestFontSize(unittest.TestCase):
    def test_height_to_pt_公文正文(self):
        # 32px / (2.0 × 0.94) = 17.0pt，已归一到 0.5
        self.assertEqual(T.pt_from_height(30, 2.0), 16.0)
        self.assertEqual(T.pt_from_height(31, 2.0), 16.5)

    def test_height_to_pt_边界(self):
        self.assertEqual(T.pt_from_height(0, 2.0), 10.5)
        self.assertEqual(T.pt_from_height(-5, 2.0), 10.5)
        self.assertLessEqual(T.pt_from_height(1000, 2.0), 60.0)

    def test_body_size_取下半档(self):
        # 偶数个时取中间两档的较小值：正文占多数，偏小的一侧更可能是正文
        self.assertEqual(T.body_size([16.5, 17.5]), 17.0)
        self.assertEqual(T.body_size([15.5, 16.0, 16.5, 22.0]), 16.0)
        self.assertEqual(T.body_size([]), 10.5)

    def test_snap_by_height_同段正文吸附(self):
        body_h, body_pt = 23.0, 12.0
        # 差 4%（22px）算正文
        self.assertEqual(T.snap_by_height(22.0, body_h, body_pt, 2.0), 12.0)
        # 差 30%（30px）不算正文，按行高换算
        self.assertNotEqual(T.snap_by_height(30.0, body_h, body_pt, 2.0), 12.0)

    def test_snap_by_height_无正文时退回换算(self):
        self.assertEqual(T.snap_by_height(30.0, 0.0, 12.0, 2.0), T.pt_from_height(30.0, 2.0))


class TestAlign(unittest.TestCase):
    LEFT, RIGHT = 140.0, 1040.0

    def test_通栏正文判左(self):
        self.assertEqual(T.classify_align(140, 1040, self.LEFT, self.RIGHT), "left")

    def test_短行居中(self):
        # 左右留白各约 26%，对称
        self.assertEqual(T.classify_align(380, 800, self.LEFT, self.RIGHT), "center")

    def test_落款靠右(self):
        # 右端贴右边界、左端空一大截
        self.assertEqual(T.classify_align(700, 1040, self.LEFT, self.RIGHT), "right")

    def test_挂缩进列表续行不误判居中(self):
        # 实测附件第二行：左留白 19%、右留白 21%，看着对称但其实是列表续行
        x0, x1 = 303, 861
        self.assertEqual(T.classify_align(x0, x1, 144, 1042), "left")

    def test_红头通栏大字判居中(self):
        # 大字几乎铺满正文宽，左右留白都很小但对称
        self.assertEqual(T.classify_align(150, 1035, self.LEFT, self.RIGHT, big_line=True), "center")

    def test_边界估计失准退回极值(self):
        # 稀疏页（只有 5 行）右边界分位会落到正文中间，正文区不足页宽 70% 时退回极值
        items = [
            {"x0": 100, "x1": 400}, {"x0": 100, "x1": 420},
            {"x0": 100, "x1": 410}, {"x0": 100, "x1": 900},
            {"x0": 100, "x1": 430},
        ]
        left, right = T.page_margins(items, 1200)
        self.assertEqual(right, 900)


class TestHeavy(unittest.TestCase):
    def test_正文不加粗(self):
        self.assertFalse(T.is_heavy("各县（市、区）生态环境保护委员会，邢台供电公司：",
                                    0.18, 16.5, 16.5, 0.9))

    def test_大字短行按标题(self):
        self.assertTrue(T.is_heavy("专项行动的通知", 0.30, 22.5, 16.5, 0.4))

    def test_黑体小标题靠墨密度(self):
        # 实测"一、提高政治站位，压实整治责任"：字号与正文相同、墨密度 0.298
        self.assertTrue(T.is_heavy("一、提高政治站位，压实整治责任", 0.298, 16.5, 16.5, 0.6))

    def test_英文行不因低墨密度翻成加粗(self):
        self.assertFalse(T.is_heavy("[A] Go swimming [B] Read books", 0.10, 14.0, 14.0, 0.15))

    def test_字号未达正文也不加粗(self):
        self.assertFalse(T.is_heavy("特此提醒。", 0.30, 14.0, 16.5, 0.2))

    def test_字体映射(self):
        self.assertEqual(T.face_for(True), "SimHei")
        self.assertEqual(T.face_for(False), "SimSun")


class TestPolish(unittest.TestCase):
    def _p(self, text, size=16.5):
        return {"text": text, "size": size, "align": "center"}

    def test_整段重复只留一份(self):
        paras = [self._p("邢台市生态环境保护委员会办公室"),
                 self._p("邢台市生态环境保护委员会办公室"),
                 self._p("关于集中开展专项行动的通知")]
        out, dropped = T.polish_paragraphs(paras)
        self.assertEqual(dropped, 1)
        self.assertEqual([p["text"] for p in out],
                         ["邢台市生态环境保护委员会办公室", "关于集中开展专项行动的通知"])

    def test_子串重复留长的(self):
        paras = [self._p("河北省自然资源厅"), self._p("河北省自然资源厅河北省农业农村厅")]
        out, dropped = T.polish_paragraphs(paras)
        self.assertEqual(dropped, 1)
        self.assertEqual(out[0]["text"], "河北省自然资源厅河北省农业农村厅")

    def test_不同字号不做去重(self):
        paras = [self._p("耕地保护工作", 22.0), self._p("耕地保护工作", 16.5)]
        out, dropped = T.polish_paragraphs(paras)
        self.assertEqual(dropped, 0)
        self.assertEqual(len(out), 2)

    def test_短文本不参与子串判据(self):
        paras = [self._p("合计"), self._p("合计金额")]
        out, dropped = T.polish_paragraphs(paras)
        self.assertEqual(dropped, 0)


if __name__ == "__main__":
    unittest.main()
