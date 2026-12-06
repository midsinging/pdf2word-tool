# -*- coding: utf-8 -*-
"""版面算法测试：段落合并与表格修正的核心判据。"""

from __future__ import annotations

import unittest

from pdf2word.core.layout import (
    find_tables_robust,
    fix_table,
    is_new_para_start,
    is_real_table,
    merge_lines,
    should_merge,
    split_inconsistent_table,
    split_title_from_table,
)

PAGE_W = 595.0


def line(text, x0=70.0, x1=520.0, top=100.0, size=10.5, align="left"):
    return {
        "text": text,
        "x0": x0,
        "x1": x1,
        "top": top,
        "bottom": top + size,
        "size": size,
        "align": align,
        "bold": False,
        "color": None,
    }


class ParagraphMergeTest(unittest.TestCase):
    def test_full_width_prev_line_merges(self):
        prev = line("这是一行写满右边距的文字内容", x1=540.0)
        cur = line("接着往下写的内容", x0=70.0, top=115.0)
        ok, reason = should_merge(prev, cur, PAGE_W)
        self.assertTrue(ok)
        self.assertIn("right", reason)

    def test_sentence_end_breaks(self):
        prev = line("上一段到此结束。", x1=300.0)
        cur = line("这是新的一段", x0=70.0, top=115.0)
        ok, reason = should_merge(prev, cur, PAGE_W)
        self.assertFalse(ok)
        self.assertEqual(reason, "prev_ends_sentence")

    def test_new_paragraph_marker_breaks(self):
        prev = line("上一行内容未完", x1=540.0)
        cur = line("一、总体要求", x0=70.0, top=115.0)
        ok, reason = should_merge(prev, cur, PAGE_W)
        self.assertFalse(ok)
        self.assertEqual(reason, "cur_starts_new")

    def test_centered_line_never_merges(self):
        prev = line("关于开展专项行动的通知", x0=180.0, x1=410.0, align="center")
        cur = line("现将有关事项通知如下", x0=70.0, top=130.0)
        ok, reason = should_merge(prev, cur, PAGE_W)
        self.assertFalse(ok)
        self.assertEqual(reason, "centered_line")

    def test_salutation_line_breaks(self):
        prev = line("现将有关事项通知如下", x1=540.0)
        cur = line("各镇人民政府：", x0=70.0, top=115.0)
        ok, reason = should_merge(prev, cur, PAGE_W)
        self.assertFalse(ok)
        self.assertEqual(reason, "salutation_line")

    def test_large_gap_breaks(self):
        prev = line("上一行", x1=300.0)
        cur = line("下一行", x0=70.0, top=160.0)
        ok, reason = should_merge(prev, cur, PAGE_W)
        self.assertFalse(ok)
        self.assertTrue(reason.startswith("large_gap"))

    def test_indented_line_starts_new_paragraph(self):
        prev = line("上一行没写满", x1=300.0)
        cur = line("这一行有明显缩进", x0=110.0, top=115.0)
        ok, reason = should_merge(prev, cur, PAGE_W)
        self.assertFalse(ok)
        self.assertEqual(reason, "cur_indented")

    def test_merge_lines_concatenates_without_space(self):
        lines = [
            line("这是一段很长的文字一直写到了右边", x1=540.0, top=100.0),
            line("然后换行继续写", x0=70.0, top=115.0),
            line("最后一句。", x0=70.0, top=130.0),
        ]
        paras, debug = merge_lines(lines, PAGE_W)
        self.assertEqual(len(paras), 1)
        self.assertEqual(paras[0]["line_count"], 3)
        self.assertNotIn(" ", paras[0]["text"])
        self.assertEqual(len(debug), 2)

    def test_merge_lines_empty_input(self):
        paras, debug = merge_lines([], PAGE_W)
        self.assertEqual(paras, [])
        self.assertEqual(debug, [])


class NewParaStartTest(unittest.TestCase):
    def test_section_markers(self):
        for t in ("一、总体要求", "（一）加强领导", "1. 目标任务", "附件：1"):
            self.assertTrue(is_new_para_start(t), msg=t)

    def test_plain_text_is_not_marker(self):
        for t in ("中华人民共和国", "第", "第一", "我们应当"):
            self.assertFalse(is_new_para_start(t), msg=t)

    def test_di_article_pattern(self):
        self.assertTrue(is_new_para_start("第三条 本规定自发布之日起施行"))
        self.assertFalse(is_new_para_start("第一次会议在某市召开"))


class TableTest(unittest.TestCase):
    def test_real_table_accepted(self):
        data = [
            ["序号", "项目", "金额"],
            ["1", "燃气管道改造", "1200"],
            ["2", "阀门更换", "300"],
        ]
        ok, reason = is_real_table(data)
        self.assertTrue(ok, msg=reason)

    def test_single_column_rejected(self):
        ok, reason = is_real_table([["只有一列"], ["内容"]])
        self.assertFalse(ok)
        self.assertIn("col", reason)

    def test_paragraph_boxed_as_table_rejected(self):
        """整段文字被边框框进来，平均长度过长 -> 伪表格。"""
        long_text = "这是一段被误框进表格的长段落内容" * 12
        data = [[long_text, long_text], [long_text, long_text]]
        ok, reason = is_real_table(data)
        self.assertFalse(ok)
        self.assertIn("avg_len", reason)

    def test_single_long_cell_is_allowed(self):
        """公文表格里常有整段内容，单个长单元格不能因此误杀真表格。"""
        data = [
            ["条款", "内容"],
            ["第一条", "本规定所称燃气主管部门，是指负责燃气行业监督管理工作的行政机关。" * 6],
            ["第二条", "燃气经营者应当建立健全安全生产责任制。"],
        ]
        ok, reason = is_real_table(data)
        self.assertTrue(ok, msg=reason)

    def test_sparse_table_rejected(self):
        data = [
            ["a", None, None, None],
            ["b", None, None, None],
            [None, None, None, None],
        ]
        ok, _ = is_real_table(data)
        self.assertFalse(ok)

    def test_title_row_split(self):
        data = [
            ["一、关键条款速览", None, None],
            ["序号", "条款", "依据"],
            ["1", "内容", "依据"],
        ]
        title, rest = split_title_from_table(data)
        self.assertEqual(title, "一、关键条款速览")
        self.assertEqual(len(rest), 2)

    def test_real_header_is_not_split(self):
        data = [
            ["序号", "项目", "金额"],
            ["1", "改造", "1200"],
        ]
        title, rest = split_title_from_table(data)
        self.assertIsNone(title)
        self.assertEqual(rest, data)

    def test_fix_table_drops_empty_columns(self):
        data = [
            ["序号", None, "项目"],
            ["1", None, "改造"],
            ["2", None, "更换"],
        ]
        result = fix_table(data)
        self.assertEqual(len(result["tables"]), 1)
        cols = max(len(r) for r in result["tables"][0])
        self.assertEqual(cols, 2)

    def test_fix_table_drops_empty_rows(self):
        data = [
            ["序号", "项目"],
            [None, None],
            ["1", "改造"],
        ]
        result = fix_table(data)
        self.assertEqual(len(result["tables"][0]), 2)

    def test_fix_table_empty_input(self):
        result = fix_table([])
        self.assertEqual(result["tables"], [])
        self.assertEqual(result["titles"], [])


if __name__ == "__main__":
    unittest.main()


class TableSplitTest(unittest.TestCase):
    """
    回归：2026-12-05 修的丢行 bug。

    原实现按"哪些格子非空"判断列结构，台账这类备注列大半为空的表，
    每行有效列集合都不同，一张 45 行的表被切成 20 段、丢了 24 行（实测）。
    现在按"行单元格数"判断，空单元格不再影响结构。
    """

    @staticmethod
    def _ledger():
        header = ["序号", "名称", "负责人", "职务", "电话", "地址", "备注一", "备注二"]
        rows = []
        for i in range(1, 46):
            rows.append([
                f"{i:02d}", f"单位{i}", f"负责人{i}", "副科长",
                f"139{i:04d}", "太行大街 1 号",
                "已核" if i % 3 == 0 else "",
                f"{i * 7 % 100} 件" if i % 2 == 0 else "",
            ])
        return [header] + rows

    def test_sparse_cells_do_not_split_table(self):
        out = split_inconsistent_table(self._ledger())
        self.assertEqual(len(out), 1, msg="空单元格多不该被当成「结构不同」")
        self.assertEqual(len(out[0]), 46, msg="45 行数据 + 1 行表头，一行都不能丢")

    def test_two_stacked_tables_with_different_width_are_split(self):
        first = [["A", "B", "C"] for _ in range(5)]
        second = [["x"] * 7 for _ in range(5)]
        out = split_inconsistent_table(first + second)
        self.assertEqual(len(out), 2)
        self.assertEqual([len(x[0]) for x in out], [3, 7])

    def test_single_row_outlier_is_absorbed(self):
        rows = [["a", "b"] for _ in range(5)] + [["合计"]] + [["c", "d"] for _ in range(4)]
        out = split_inconsistent_table(rows)
        self.assertEqual(len(out), 1, msg="单行段（合计行）应并入邻段，不该单独成表")

    def test_short_table_is_untouched(self):
        rows = [["a", "b"], ["c"], ["d", "e"]]
        self.assertEqual(split_inconsistent_table(rows), [rows])


class TableStructureRegressionTest(unittest.TestCase):
    """
    2026-12-06：对照 WPS 产物发现的现状差距（地价表 11 列被砍成 6 列）。

    两处根因：
      1. 表头写了列名、但整列没数据的"空数据列"被当伪列删掉 —— 空是数据，不是结构；
      2. 策略评分按填充率，而"少认列"会让填充率虚高 —— text 策略以 0.04 分险胜 lines。
    """

    @staticmethod
    def _land_price_table():
        """地价表原型：地区 + 区片1..6，多数行只填到区片3，后面整列为空。"""
        header = ["地 区"] + [f"区片{i}" for i in range(1, 7)]
        rows = [
            ["藁城区", "151000", "130000", "128000", "", "", ""],
            ["鹿泉区", "128000", "111000", "96000", "", "", ""],
            ["栾城区", "148000", "128000", "126000", "", "", ""],
        ]
        return [header] + rows

    def test_header_defined_empty_columns_survive(self):
        out = fix_table(self._land_price_table())
        self.assertEqual(len(out["tables"]), 1)
        cols = max(len(r) for r in out["tables"][0])
        self.assertEqual(cols, 7, msg="表头点名的列不能因为没数据被删")

    def test_all_empty_header_column_still_dropped(self):
        """表头也没写的空列才是伪列（老行为不能丢）。"""
        data = [
            ["序号", None, "项目"],
            ["1", None, "改造"],
            ["2", None, "更换"],
        ]
        out = fix_table(data)
        cols = max(len(r) for r in out["tables"][0])
        self.assertEqual(cols, 2)

    def test_full_header_allows_low_fill(self):
        """自地板：表头每一列都有字，填充率 0.26 也是真表格。"""
        header = ["地 区"] + [f"区片{i}" for i in range(1, 11)]
        rows = [["古冶区", "75000"] + [""] * 9 for _ in range(17)]
        ok, reason = is_real_table([header] + rows)
        self.assertTrue(ok, msg=reason)

    def test_sparse_header_still_low_fill_rejected(self):
        """表头只有 1 个格子的空网格，还是伪表格。"""
        data = [["标题", None, None, None]] + [["内容", None, None, None] for _ in range(8)]
        ok, _ = is_real_table(data)
        self.assertFalse(ok)

    def test_lines_strategy_beats_fatter_text_strategy(self):
        """真边框策略优先：text 策略填充率更高也不许翻盘。"""
        lines_rows = [
            ["序号", "名称", "地址", "负责人", "电话", "备注1", "备注2"],
            ["1", "甲", "街 1 号", "张三", "139", "", ""],
            ["2", "乙", "街 2 号", "李四", "138", "", ""],
        ]
        text_rows = [["1", "甲", "街 1 号"], ["2", "乙", "街 2 号"]]

        class _FakeTable:
            def __init__(self, rows):
                self._rows = rows
                self.bbox = (0, 0, 100, 100)

            def extract(self):
                return self._rows

        class _FakePage:
            def find_tables(self, table_settings=None):
                name = (table_settings or {}).get("vertical_strategy")
                if name == "lines":
                    return [_FakeTable(lines_rows)]
                return [_FakeTable(text_rows)]

        tables, strategy, _fill, _rej = find_tables_robust(_FakePage())
        self.assertEqual(strategy["vertical_strategy"], "lines")
        self.assertEqual(len(tables[0].extract()[0]), 7)
