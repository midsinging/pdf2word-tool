# -*- coding: utf-8 -*-
"""OCR 分档提示语测试。

阈值依据五份真实样本的实测值标定，这里用同样的数值验证分档边界。
"""

from __future__ import annotations

import unittest

from pdf2word.core.hints import (
    LEVEL_CHECK,
    LEVEL_NONE,
    LEVEL_OK,
    LEVEL_UNRELIABLE,
    build_hints,
    build_xlsx_hints,
)


def stats(scanned=0, ocr_avg=None, photo=None, low_lines=0, text=0):
    return {
        "scanned_pages": scanned,
        "text_pages": text,
        "ocr_avg": ocr_avg,
        "photo_avg": photo,
        "ocr_low_lines": low_lines,
    }


class HintsTest(unittest.TestCase):
    def test_text_pdf_gets_no_hint(self):
        h = build_hints(stats(scanned=0, text=6))
        self.assertEqual(h.level, LEVEL_NONE)
        self.assertEqual(h.messages, [])
        self.assertFalse(h.needs_attention)

    def test_printed_scan_is_ok(self):
        """F 红头公文实测：置信度 0.79，翻拍特征 0.02 -> 建议抽查。"""
        h = build_hints(stats(scanned=6, ocr_avg=0.7895, photo=0.018))
        self.assertEqual(h.level, LEVEL_OK)
        self.assertFalse(h.needs_attention)
        self.assertTrue(any("建议抽看" in m for m in h.messages))

    def test_photo_scan_is_check(self):
        """C 用地申请表实测：置信度 0.71，翻拍特征 0.37 -> 需人工校对。"""
        h = build_hints(stats(scanned=4, ocr_avg=0.7146, photo=0.374))
        self.assertEqual(h.level, LEVEL_CHECK)
        self.assertTrue(h.needs_attention)
        self.assertTrue(any("人工校对" in m for m in h.messages))

    def test_photo_scan_warns_about_handwriting(self):
        h = build_hints(stats(scanned=4, ocr_avg=0.7146, photo=0.374))
        self.assertTrue(any("手写" in m for m in h.messages))

    def test_high_photo_score_overrides_good_confidence(self):
        """D 影像说明实测：置信度 0.82 不错，但翻拍特征 0.72 -> 仍需校对。"""
        h = build_hints(stats(scanned=6, ocr_avg=0.8184, photo=0.721))
        self.assertEqual(h.level, LEVEL_CHECK)

    def test_low_confidence_is_unreliable(self):
        h = build_hints(stats(scanned=3, ocr_avg=0.55, photo=0.1))
        self.assertEqual(h.level, LEVEL_UNRELIABLE)
        self.assertTrue(any("无法可靠识别" in m for m in h.messages))

    def test_missing_confidence_is_unreliable(self):
        """扫描页一页都没识别出文字时 ocr_avg 为 None，不能当成没问题。"""
        h = build_hints(stats(scanned=3, ocr_avg=None, photo=0.0))
        self.assertEqual(h.level, LEVEL_UNRELIABLE)

    def test_low_confidence_lines_add_warning(self):
        h = build_hints(stats(scanned=6, ocr_avg=0.9, photo=0.0, low_lines=3))
        self.assertTrue(any("低于 50%" in m for m in h.messages))

    def test_scanned_table_limitation_always_disclosed(self):
        """扫描件表格不重建是硬能力边界，任何扫描件都必须告知。"""
        for kwargs in (
            {"ocr_avg": 0.95, "photo": 0.0},
            {"ocr_avg": 0.71, "photo": 0.4},
            {"ocr_avg": 0.4, "photo": 0.9},
        ):
            h = build_hints(stats(scanned=2, **kwargs))
            self.assertTrue(
                any("表格不会重建" in m for m in h.messages),
                msg=f"缺少表格局限提示：{kwargs}",
            )

    def test_boundary_values(self):
        # 恰好等于阈值：0.75 且无翻拍特征 -> OK
        self.assertEqual(build_hints(stats(scanned=1, ocr_avg=0.75, photo=0.0)).level, LEVEL_OK)
        # 略低于 0.75 -> CHECK
        self.assertEqual(build_hints(stats(scanned=1, ocr_avg=0.74, photo=0.0)).level, LEVEL_CHECK)
        # 恰好 0.70 -> CHECK；略低 -> UNRELIABLE
        self.assertEqual(
            build_hints(stats(scanned=1, ocr_avg=0.70, photo=0.0)).level, LEVEL_CHECK
        )
        self.assertEqual(
            build_hints(stats(scanned=1, ocr_avg=0.69, photo=0.0)).level, LEVEL_UNRELIABLE
        )


class XlsxHintsTest(unittest.TestCase):
    """「PDF 转 Excel」的提示语（原先完全没有单测，靠验收脚本间接覆盖）。"""

    @staticmethod
    def _stats(**kw):
        base = {
            "tables": 1,
            "sheets": 1,
            "data_rows": 5,
            "pages": 1,
            "scanned_pages": 0,
            "pages_without_table": 0,
            "scan_tables": 0,
            "scan_table_failed": {},
            "merged_tables": 0,
            "ambiguous_continuations": 0,
            "mixed_pages": 0,
            "long_cells": 0,
        }
        base.update(kw)
        return base

    def test_clean_export_has_only_headline(self):
        h = build_xlsx_hints(self._stats())
        self.assertEqual(len(h.messages), 1)
        self.assertIn("已把正文与 1 张表按原文顺序导出", h.messages[0])

    def test_scan_table_failure_not_reported_twice(self):
        """
        真 bug 回归：扫描件"疑似有表但没重建"的页，原先会被
        "疑似表格未能重建"和"没有识别到表格"两条提示各报一次，
        用户看到 2 页有表 + 2 页无表，以为共 4 页出问题。
        """
        h = build_xlsx_hints(
            self._stats(
                scanned_pages=2,
                pages_without_table=2,
                scan_table_failed={"无框": 2},
                ocr_avg=0.9,
            )
        )
        rebuilt_fail = [m for m in h.messages if "未能重建" in m]
        no_table = [m for m in h.messages if "没有识别到表格" in m]
        self.assertEqual(len(rebuilt_fail), 1)
        self.assertEqual(no_table, [], "同一批页被两条提示重复报了")

    def test_bare_pages_reported_when_not_failed(self):
        h = build_xlsx_hints(self._stats(pages_without_table=2))
        self.assertTrue(any("另有 2 页没有识别到表格" in m for m in h.messages))

    def test_partial_failure_only_counts_the_rest(self):
        """3 页无表，其中 2 页是重建失败：无表提示只该说剩下的 1 页。"""
        h = build_xlsx_hints(
            self._stats(
                scanned_pages=3,
                pages_without_table=3,
                scan_table_failed={"无框": 2},
                ocr_avg=0.9,
            )
        )
        self.assertTrue(any("另有 2 页疑似表格未能重建" in m for m in h.messages))
        self.assertTrue(any("另有 1 页没有识别到表格" in m for m in h.messages))

    def test_mixed_page_message(self):
        h = build_xlsx_hints(self._stats(mixed_pages=1))
        self.assertTrue(any("1 页是正文与表格混排" in m for m in h.messages))

    def test_merged_message(self):
        h = build_xlsx_hints(self._stats(merged_tables=2))
        self.assertTrue(any("2 处跨页续表已合并" in m for m in h.messages))

    def test_long_cell_message(self):
        h = build_xlsx_hints(self._stats(long_cells=3))
        self.assertTrue(any("32767" in m and "3 个单元格" in m for m in h.messages))

    def test_scanned_without_avg_does_not_crash(self):
        """有扫描页但一条都没识别出（ocr_avg 键不存在）时不许崩。"""
        h = build_xlsx_hints(self._stats(scanned_pages=1))
        self.assertIn(h.level, (LEVEL_UNRELIABLE, LEVEL_CHECK, LEVEL_OK, LEVEL_NONE))
        self.assertTrue(any("扫描件" in m for m in h.messages))


if __name__ == "__main__":
    unittest.main()