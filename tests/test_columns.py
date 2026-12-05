# -*- coding: utf-8 -*-
"""双栏识别与阅读顺序测试。

背景：cluster_lines 是按水平线聚词的，双栏页面上左右两栏同一高度的词会被聚成一"行"，
顺序天然是左右交替的。2026-12-05 加了栏位识别，这里守住三件事：
  1. 单栏页面绝不能被误判成双栏（否则所有单栏文档的段落合并都会变）；
  2. 真双栏要认出来；
  3. 认出后顺序必须是"左栏读完再右栏"，跨栏标题排在最前。
"""

from __future__ import annotations

import unittest

from pdf2word.core.textpage import (
    cluster_lines,
    detect_columns,
    lines_from_clusters,
    merge_two_column_lines,
    split_words_by_column,
)

PAGE_W = 595.0
PAGE_H = 842.0
COL_L = (72.0, 282.0)
COL_R = (310.0, 520.0)


def word(text, x0, top, width=40.0, size=10.5):
    return {
        "text": text,
        "x0": x0,
        "x1": x0 + width,
        "top": top,
        "bottom": top + size,
        "size": size,
        "fontname": "Song",
        "non_stroking_color": None,
    }


def _two_column_words(rows=24, step=20.0):
    """左右两栏各造 rows 行词，右栏起点明显在页面中线右侧。"""
    words = []
    for i in range(rows):
        top = 80 + i * step
        # 宽度取 0.6 栏宽：既够宽（能过"栏太窄"判据），又没写满（不会触发合并成一段），
        # 这样每行独立成段，才能验证"左栏全部在右栏之前"
        words.append(word(f"左{i:02d}", COL_L[0], top, width=(COL_L[1] - COL_L[0]) * 0.6))
        words.append(word(f"右{i:02d}", COL_R[0], top, width=(COL_R[1] - COL_R[0]) * 0.6))
    return words


class DetectColumnsTest(unittest.TestCase):
    def test_two_columns_detected(self):
        words = _two_column_words()
        cols = detect_columns(words, PAGE_W, PAGE_H)
        self.assertIsNotNone(cols)
        self.assertAlmostEqual(cols["split"], PAGE_W / 2)
        self.assertEqual(cols["left_count"], 24)
        self.assertEqual(cols["right_count"], 24)

    def test_single_column_not_detected(self):
        # 通栏正文：每行都从左边距写到右边距
        words = [word(f"通栏第{i}行", 72.0, 80 + i * 20, width=440.0) for i in range(20)]
        self.assertIsNone(detect_columns(words, PAGE_W, PAGE_H))

    def test_narrow_sidebar_is_not_two_columns(self):
        """左边一小段旁注 + 右边正文，不能当成双栏。"""
        words = []
        for i in range(24):
            top = 80 + i * 20
            words.append(word("注", 78.0, top, width=12.0))  # 很窄
            words.append(word(f"正文第{i}行内容较长", COL_R[0], top, width=COL_R[1] - COL_R[0]))
        self.assertIsNone(detect_columns(words, PAGE_W, PAGE_H))

    def test_too_few_words(self):
        self.assertIsNone(detect_columns(_two_column_words(rows=4), PAGE_W, PAGE_H))

    def test_split_words_by_column(self):
        words = _two_column_words(rows=2) + [word("跨栏标题", 150.0, 40, width=300.0)]
        left, right, spanning = split_words_by_column(words, PAGE_W / 2)
        self.assertEqual(len(left), 2)
        self.assertEqual(len(right), 2)
        self.assertEqual(len(spanning), 1)


class ReadingOrderTest(unittest.TestCase):
    def _build(self):
        words = _two_column_words(rows=20)
        cols = detect_columns(words, PAGE_W, PAGE_H)
        left_w, right_w, full_w = split_words_by_column(words, cols["split"])
        return (
            lines_from_clusters(cluster_lines(left_w), PAGE_W),
            lines_from_clusters(cluster_lines(right_w), PAGE_W),
            lines_from_clusters(cluster_lines(full_w), PAGE_W),
            cols,
        )

    def test_left_column_before_right(self):
        left, right, full, cols = self._build()
        paras, _ = merge_two_column_lines(left, right, full, cols, PAGE_W)
        joined = "".join(p["text"] for p in paras)
        # 左栏 20 行必须全部排在右栏之前（中间的行可能被合并成一段，顺序才是要验的东西）
        self.assertTrue(joined.startswith("左00左01"))
        self.assertLess(joined.index("左19"), joined.index("右00"), msg=joined[:80])
        self.assertTrue(joined.endswith("右19"))

    def test_spanning_title_comes_first(self):
        words = _two_column_words(rows=20) + [word("跨栏标题", 150.0, 40, width=300.0)]
        cols = detect_columns(words, PAGE_W, PAGE_H)
        left_w, right_w, full_w = split_words_by_column(words, cols["split"])
        paras, _ = merge_two_column_lines(
            lines_from_clusters(cluster_lines(left_w), PAGE_W),
            lines_from_clusters(cluster_lines(right_w), PAGE_W),
            lines_from_clusters(cluster_lines(full_w), PAGE_W),
            cols,
            PAGE_W,
        )
        self.assertEqual(paras[0]["text"], "跨栏标题")
        rest = "".join(p["text"] for p in paras[1:])
        self.assertTrue(rest.startswith("左00"), msg=rest[:60])
        self.assertLess(rest.index("左19"), rest.index("右00"))
        self.assertTrue(rest.endswith("右19"))

    def test_lines_within_column_merge_into_paragraph(self):
        """
        同栏内续行必须合成一段 —— 若把页面全宽当栏宽判"是否写到右边距"，
        每行都会被判成"没写满"，段落就会被逐行拆开。
        """
        words = []
        for i in range(24):  # 行行写到栏右边界 -> 同栏内应当合并成一段
            words.append(word(f"续行{i}", COL_L[0], 80 + i * 20, width=COL_L[1] - COL_L[0]))
        for i in range(24):
            words.append(word(f"右栏{i}", COL_R[0], 80 + i * 20, width=COL_R[1] - COL_R[0]))
        cols = detect_columns(words, PAGE_W, PAGE_H)
        self.assertIsNotNone(cols)
        left_w, right_w, full_w = split_words_by_column(words, cols["split"])
        paras, _ = merge_two_column_lines(
            lines_from_clusters(cluster_lines(left_w), PAGE_W),
            lines_from_clusters(cluster_lines(right_w), PAGE_W),
            lines_from_clusters(cluster_lines(full_w), PAGE_W),
            cols,
            PAGE_W,
        )
        self.assertEqual(len(paras), 2, msg=f"每栏应合成 1 段，实际 {[p['text'][:6] for p in paras]}")
        self.assertTrue(paras[0]["text"].startswith("续行0"))


if __name__ == "__main__":
    unittest.main()
