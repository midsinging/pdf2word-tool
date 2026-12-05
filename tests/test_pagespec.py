# -*- coding: utf-8 -*-
"""页码区间规范测试（纯逻辑，不碰磁盘）。"""

from __future__ import annotations

import unittest

from pdf2word.core.pagespec import (
    MODE_EVERY,
    MODE_PARTS,
    MODE_RANGES,
    PageRange,
    build_plan,
    parse_range_text,
    ranges_by_every,
    ranges_by_parts,
)
from pdf2word.infra.errors import PageSpecError


def _pairs(ranges):
    return [(r.start, r.end) for r in ranges]


class ParseRangeTextTest(unittest.TestCase):
    def test_basic_list(self):
        ranges, clamped = parse_range_text("1-3,5,8-10", 11)
        self.assertEqual(_pairs(ranges), [(1, 3), (5, 5), (8, 10)])
        self.assertEqual(clamped, 0)

    def test_full_width_and_chinese_separators(self):
        ranges, _ = parse_range_text("1－3，5、8至10；11", 11)
        self.assertEqual(_pairs(ranges), [(1, 3), (5, 5), (8, 10), (11, 11)])

    def test_open_start_and_open_end(self):
        ranges, _ = parse_range_text("-5,7-", 11)
        self.assertEqual(_pairs(ranges), [(1, 5), (7, 11)])

    def test_all_word(self):
        ranges, _ = parse_range_text("全部", 11)
        self.assertEqual(_pairs(ranges), [(1, 11)])

    def test_newlines_and_spaces(self):
        ranges, _ = parse_range_text("1-2\n3\n  4-5 ", 11)
        self.assertEqual(_pairs(ranges), [(1, 2), (3, 3), (4, 5)])

    def test_overshoot_is_clamped_not_rejected(self):
        """用户常写 1-999，截断到末页比报错合适。"""
        ranges, clamped = parse_range_text("1-999", 11)
        self.assertEqual(_pairs(ranges), [(1, 11)])
        self.assertEqual(clamped, 1)

    def test_order_is_kept_as_written(self):
        ranges, _ = parse_range_text("8-10,1-2", 11)
        self.assertEqual(_pairs(ranges), [(8, 10), (1, 2)])

    # ---- 非法输入

    def test_empty(self):
        for text in ("", "   ", ",,,"):
            with self.assertRaises(PageSpecError):
                parse_range_text(text, 11)

    def test_garbage_token(self):
        with self.assertRaises(PageSpecError) as ctx:
            parse_range_text("1-3,abc", 11)
        self.assertEqual(ctx.exception.code, "bad_page_spec")
        self.assertIn("看不懂", ctx.exception.message)

    def test_zero_page(self):
        with self.assertRaises(PageSpecError):
            parse_range_text("0-3", 11)

    def test_reversed_range(self):
        with self.assertRaises(PageSpecError) as ctx:
            parse_range_text("5-3", 11)
        self.assertIn("大于", ctx.exception.message)

    def test_start_beyond_total(self):
        with self.assertRaises(PageSpecError) as ctx:
            parse_range_text("12-14", 11)
        self.assertIn("超过总页数", ctx.exception.message)


class EveryAndPartsTest(unittest.TestCase):
    def test_every(self):
        self.assertEqual(_pairs(ranges_by_every(11, 3)), [(1, 3), (4, 6), (7, 9), (10, 11)])

    def test_every_exact_multiple(self):
        self.assertEqual(_pairs(ranges_by_every(10, 5)), [(1, 5), (6, 10)])

    def test_every_larger_than_total(self):
        self.assertEqual(_pairs(ranges_by_every(4, 10)), [(1, 4)])

    def test_every_invalid(self):
        with self.assertRaises(PageSpecError):
            ranges_by_every(11, 0)

    def test_parts_remainder_goes_first(self):
        """11 页分 3 份 -> 4/4/3，余数补给前面的份。"""
        self.assertEqual(_pairs(ranges_by_parts(11, 3)), [(1, 4), (5, 8), (9, 11)])

    def test_parts_one(self):
        self.assertEqual(_pairs(ranges_by_parts(11, 1)), [(1, 11)])

    def test_parts_more_than_pages(self):
        with self.assertRaises(PageSpecError) as ctx:
            ranges_by_parts(3, 5)
        self.assertIn("每份至少要 1 页", ctx.exception.message)

    def test_zero_total(self):
        with self.assertRaises(PageSpecError):
            ranges_by_every(0, 2)


class LabelTest(unittest.TestCase):
    def test_label_pads_by_total(self):
        self.assertEqual(PageRange(1, 3).label(11), "第01-03页")
        self.assertEqual(PageRange(5, 5).label(11), "第05页")
        self.assertEqual(PageRange(1, 3).label(100), "第001-003页")
        # 个位数总页数也至少两位，保证排序稳定
        self.assertEqual(PageRange(1, 2).label(9), "第01-02页")

    def test_as_text(self):
        self.assertEqual(PageRange(1, 3).as_text(), "1-3")
        self.assertEqual(PageRange(5, 5).as_text(), "5")

    def test_count_and_zero_based(self):
        r = PageRange(3, 5)
        self.assertEqual(r.count, 3)
        self.assertEqual(r.zero_based(), (2, 5))

    def test_invalid_range_object(self):
        with self.assertRaises(PageSpecError):
            PageRange(4, 2)
        with self.assertRaises(PageSpecError):
            PageRange(0, 2)


class BuildPlanTest(unittest.TestCase):
    def test_ranges_mode(self):
        plan = build_plan(11, mode=MODE_RANGES, spec="1-3,5")
        self.assertEqual(plan.count, 2)
        self.assertEqual(plan.ranges_text(), "1-3,5")
        self.assertIn("按页码范围拆成 2 份", plan.describe())

    def test_every_mode(self):
        plan = build_plan(11, mode=MODE_EVERY, every=4)
        self.assertEqual(_pairs(plan.parts), [(1, 4), (5, 8), (9, 11)])

    def test_parts_mode(self):
        plan = build_plan(11, mode=MODE_PARTS, parts=2)
        self.assertEqual(_pairs(plan.parts), [(1, 6), (7, 11)])

    def test_describe_mentions_clamp(self):
        plan = build_plan(11, mode=MODE_RANGES, spec="1-999")
        self.assertIn("截断", plan.describe())

    def test_unknown_mode(self):
        with self.assertRaises(PageSpecError):
            build_plan(11, mode="magic")


if __name__ == "__main__":
    unittest.main()
