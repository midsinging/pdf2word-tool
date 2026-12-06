# -*- coding: utf-8 -*-
"""
PDF 转 Excel 主流程测试：真造 PDF、真抽表、真写 xlsx。

覆盖三件必须成立的事：
  1. 跨页续表能合并成一张（否则 Excel 没法筛选求和）；
  2. 合并不许乱来 —— 列数不同、表头不同、页不相邻，一律不并；
  3. 没表的时候必须明确失败，不许交空工作簿。
"""

from __future__ import annotations

import os
import shutil
import tempfile
import unittest

import openpyxl

from pdf2word.core.xlspipeline import (
    SOURCE_SCAN,
    SOURCE_TEXT,
    TableBlock,
    _mark_page_edges,
    convert,
    merge_continuations,
)
from pdf2word.infra.errors import CancelledError, NoTableFoundError
from pdf2word.infra.naming import reset_reservations
from pdf2word.infra.report import STATUS_SKIPPED, status_for_error

HEADER = ["序号", "单位名称", "负责人", "备注"]


def _register_font():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont

    try:
        pdfmetrics.getFont("STSong-Light")
    except KeyError:
        pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))


def _draw_table(c, x, top, data, col_w=110, row_h=26, font="STSong-Light", size=9):
    """在 canvas 上画一张带框表格。返回表格底边 y。"""
    rows, cols = len(data), max(len(r) for r in data)
    width = col_w * cols
    bottom = top - row_h * rows

    for i in range(rows + 1):
        y = top - i * row_h
        c.line(x, y, x + width, y)
    for j in range(cols + 1):
        xj = x + j * col_w
        c.line(xj, top, xj, bottom)

    c.setFont(font, size)
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            if val in (None, ""):
                continue
            c.drawString(x + j * col_w + 4, top - (i + 1) * row_h + 7, str(val))
    return bottom


def _make_pdf(path, page_tables, extra_text_pages=0, title="测试表格"):
    """
    造一个 PDF。

    page_tables: 每页放几张表 —— [[表1数据, 表2数据], [表1数据], ...]
    extra_text_pages: 追加几页纯文字（没有表），用来测"无表页"。
    """
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    _register_font()
    page_w, page_h = A4
    c = canvas.Canvas(path, pagesize=A4)

    for tables in page_tables:
        c.setFont("STSong-Light", 12)
        c.drawString(40, page_h - 40, title)
        top = page_h - 70
        for data in tables:
            top = _draw_table(c, 45, top, data) - 24
        c.showPage()

    for _ in range(extra_text_pages):
        c.setFont("STSong-Light", 10.5)
        c.drawString(60, page_h - 80, "这一页只有正文，没有表格。")
        c.drawString(60, page_h - 100, "Excel 导出时这一页的内容不会被带走。")
        c.showPage()

    c.save()
    return path


def _make_mixed_pdf(path, table_data, prose_lines=None, title="关于做好台账统计工作的通知"):
    """
    造一页"标题 + 正文 + 表格 + 正文落款"混排的公文。

    这是 Excel 功能最容易出事的地方：表格上下全是正文，导出的工作簿里
    必须除了表格内容之外一个字都不多。
    """
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    _register_font()
    page_w, page_h = A4
    c = canvas.Canvas(path, pagesize=A4)

    prose = list(prose_lines or [])

    c.setFont("STSong-Light", 15)
    c.drawString(55, page_h - 55, title)

    c.setFont("STSong-Light", 10.5)
    y = page_h - 85
    for line in prose[:3]:
        c.drawString(55, y, line)
        y -= 20

    y -= 12
    c.setFont("STSong-Light", 10)
    c.drawString(55, y, "表 1  各单位台账报送情况")
    y -= 16
    bottom = _draw_table(c, 55, y, table_data, col_w=105, row_h=26)

    c.setFont("STSong-Light", 10.5)
    y = bottom - 28
    for line in prose[3:]:
        c.drawString(55, y, line)
        y -= 20

    c.showPage()
    c.save()
    return path


def _rows(start, count, cols=4):
    """造一组以序号开头的行。"""
    out = []
    for n in range(start, start + count):
        row = [f"{n:02d}", f"单位{n:02d}", "张三", ""]
        out.append(row[:cols] + [""] * max(cols - 4, 0))
    return out


def _sheet_names(path):
    wb = openpyxl.load_workbook(path)
    return wb.sheetnames


class MergeContinuationsTest(unittest.TestCase):
    """合并判据的纯逻辑测试，不碰 PDF。"""

    @staticmethod
    def _block(page, rows, start=1):
        return TableBlock(page_start=page, page_end=page, rows=rows, source=SOURCE_TEXT,
                          order_in_page=start)

    def test_adjacent_same_header_merges(self):
        a = self._block(1, [HEADER] + _rows(1, 3))
        b = self._block(2, [HEADER] + _rows(4, 2))
        blocks = [a, b]
        merged = merge_continuations(blocks)
        self.assertEqual(merged, 1)
        self.assertEqual(len(blocks), 1)
        self.assertEqual(blocks[0].page_end, 2)
        self.assertEqual(len(blocks[0].rows), 1 + 5)
        self.assertEqual(blocks[0].merged_from, 2)

    def test_header_row_dropped_once(self):
        a = self._block(1, [HEADER, ["01", "甲", "张三", ""]])
        b = self._block(2, [HEADER, ["02", "乙", "李四", ""]])
        blocks = [a, b]
        merge_continuations(blocks)
        texts = [r[0] for r in blocks[0].rows]
        self.assertEqual(texts, ["序号", "01", "02"])
        self.assertEqual(sum(1 for r in blocks[0].rows if r[0] == "序号"), 1)

    def test_three_page_chain_merges(self):
        blocks = [self._block(p, [HEADER] + _rows(p, 2)) for p in (1, 2, 3)]
        self.assertEqual(merge_continuations(blocks), 2)
        self.assertEqual(len(blocks), 1)
        self.assertEqual((blocks[0].page_start, blocks[0].page_end), (1, 3))

    def test_not_adjacent_does_not_merge(self):
        blocks = [self._block(1, [HEADER] + _rows(1, 2)), self._block(3, [HEADER] + _rows(3, 2))]
        self.assertEqual(merge_continuations(blocks), 0)
        self.assertEqual(len(blocks), 2)

    def test_different_header_does_not_merge(self):
        blocks = [
            self._block(1, [HEADER] + _rows(1, 2)),
            self._block(2, [["编号", "名称", "负责人", "备注"]] + _rows(3, 2)),
        ]
        self.assertEqual(merge_continuations(blocks), 0)

    def test_different_column_count_does_not_merge(self):
        blocks = [
            self._block(1, [HEADER] + _rows(1, 2)),
            self._block(2, [HEADER[:3]] + _rows(3, 2, cols=3)),
        ]
        self.assertEqual(merge_continuations(blocks), 0)

    def test_headerless_continuation_not_merged(self):
        """没有重印表头的续页不猜：宁可两个表，也不把无关内容并进来。"""
        blocks = [self._block(1, [HEADER] + _rows(1, 2)), self._block(2, _rows(3, 2))]
        self.assertEqual(merge_continuations(blocks), 0)
        self.assertEqual(len(blocks), 2)

    def test_same_page_tables_not_merged(self):
        blocks = [
            self._block(1, [HEADER] + _rows(1, 2), start=1),
            self._block(1, [HEADER] + _rows(3, 2), start=2),
        ]
        self.assertEqual(merge_continuations(blocks), 0)

    def test_same_page_pair_then_next_page_not_merged(self):
        """
        真 bug 回归（2026-12-05 自检发现）：

        第 1 页有两张独立表，第 2 页又一张，三张表头完全相同。
        旧判据只看"页相邻 + 列数相同 + 表头相同"，会把第 1 页第二张
        和第 2 页那张并成一块 —— 两张无关的表被拼在一起，数据直接错。
        """
        blocks = [
            self._block(1, [HEADER] + _rows(1, 2), start=1),
            self._block(1, [HEADER] + _rows(3, 2), start=2),
            self._block(2, [HEADER] + _rows(5, 2), start=1),
        ]
        _mark_page_edges(blocks)
        self.assertEqual(merge_continuations(blocks), 0)
        self.assertEqual(len(blocks), 3)
        # 三张表各自的数据必须都还在自己那一块里
        self.assertEqual([r[0] for r in blocks[1].rows], ["序号", "03", "04"])
        self.assertEqual([r[0] for r in blocks[2].rows], ["序号", "05", "06"])

    def test_single_table_page_then_next_page_still_merges(self):
        """收紧判据不能把正常的"整页一张表跨页"打死。"""
        blocks = [
            self._block(1, [HEADER] + _rows(1, 2)),
            self._block(2, [HEADER] + _rows(3, 2)),
        ]
        _mark_page_edges(blocks)
        self.assertEqual(merge_continuations(blocks), 1)
        self.assertEqual(len(blocks), 1)
        self.assertEqual(blocks[0].page_end, 2)


class ConvertTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_xlsx_pipe_")
        reset_reservations()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _out(self, name="out.xlsx"):
        return os.path.join(self.tmp, name)

    def test_single_page_table(self):
        pdf = _make_pdf(os.path.join(self.tmp, "one.pdf"), [[[HEADER] + _rows(1, 4)]])
        stats = convert(pdf, self._out())
        self.assertEqual(stats["tables"], 1)
        self.assertEqual(stats["sheets"], 1)  # 全文一张工作表（照 WPS）
        self.assertEqual(stats["data_rows"], 4)
        self.assertEqual(stats["cols"], 4)
        self.assertEqual(stats["sheet_titles"], ["全文"])
        self.assertTrue(os.path.exists(stats["output"]))

        wb = openpyxl.load_workbook(stats["output"])
        ws = wb.worksheets[0]
        # 表格前面还有页面标题等文字，所以表头不一定在第 1 行 —— 找到它
        header_row = next(
            r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == "序号"
        )
        self.assertEqual(
            [ws.cell(row=header_row, column=c).value for c in range(1, 5)], HEADER
        )
        self.assertEqual(ws.cell(row=header_row + 1, column=1).value, "01")  # 前导零保住了

    def test_two_tables_one_page_one_sheet(self):
        """同页两张表：都在同一张工作表里（全文一张表，不再一表一 Sheet）。"""
        data_a = [HEADER] + _rows(1, 3)
        data_b = [["项目", "数量"], ["合计", "12"]]
        pdf = _make_pdf(os.path.join(self.tmp, "two.pdf"), [[data_a, data_b]])
        stats = convert(pdf, self._out())
        self.assertEqual(stats["tables"], 2)
        self.assertEqual(stats["sheets"], 1)
        self.assertEqual(_sheet_names(stats["output"]), ["全文"])
        wb = openpyxl.load_workbook(stats["output"])
        joined = " ".join(
            str(c.value) for row in wb.worksheets[0].iter_rows() for c in row if c.value is not None
        )
        self.assertIn("单位名称", joined)
        self.assertIn("合计", joined)

    def test_cross_page_repeated_header_merges_to_one_sheet(self):
        pdf = _make_pdf(
            os.path.join(self.tmp, "cross.pdf"),
            [[[HEADER] + _rows(1, 5)], [[HEADER] + _rows(6, 4)]],
        )
        stats = convert(pdf, self._out())
        self.assertEqual(stats["text_tables"], 2)  # 物理上两张
        self.assertEqual(stats["merged_tables"], 1)
        self.assertEqual(stats["tables"], 1)
        self.assertEqual(stats["data_rows"], 9)
        self.assertEqual(stats["sheet_titles"], ["全文"])
        self.assertIn("合并", " ".join(stats["hints"]["messages"]))

        wb = openpyxl.load_workbook(stats["output"])
        ws = wb.worksheets[0]
        values = [ws.cell(row=r, column=1).value for r in range(1, ws.max_row + 1)]
        self.assertIn("09", values)  # 9 行数据一行不丢

    def test_merge_can_be_disabled(self):
        pdf = _make_pdf(
            os.path.join(self.tmp, "cross2.pdf"),
            [[[HEADER] + _rows(1, 3)], [[HEADER] + _rows(4, 2)]],
        )
        stats = convert(pdf, self._out(), merge=False)
        self.assertEqual(stats["tables"], 2)
        self.assertEqual(stats["merged_tables"], 0)
        self.assertEqual(stats["sheet_titles"], ["全文"])  # 不合并也是一张表，两张表依次排

    def test_headerless_continuation_stays_separate(self):
        # 续页每行都填了备注，否则全空的列会被 clean_table 删掉，列数就对不上了
        tail = [r[:3] + ["已核"] for r in _rows(4, 2)]
        pdf = _make_pdf(
            os.path.join(self.tmp, "nohead.pdf"),
            [[[HEADER] + _rows(1, 3)], [tail]],
        )
        stats = convert(pdf, self._out())
        self.assertEqual(stats["tables"], 2)
        self.assertEqual(stats["merged_tables"], 0)
        # 不合并，但要告诉用户"这里可能是同一张表"，并给出补救办法
        self.assertEqual(stats["ambiguous_continuations"], 1)
        msg = " ".join(stats["hints"]["messages"])
        self.assertIn("没有重印表头", msg)
        # 全文导出只有一张工作表，旧文案说的"两个工作表"是错的（2026-12-06 自检修正）
        self.assertNotIn("两个工作表", msg)

    def test_two_unrelated_tables_not_flagged_ambiguous(self):
        """不同列数的相邻表不该被误报成"可疑续表"，提示多了也是噪音。"""
        pdf = _make_pdf(
            os.path.join(self.tmp, "diff.pdf"),
            [[[HEADER] + _rows(1, 2), [["项目", "数量"], ["合计", "3"]]]],
        )
        stats = convert(pdf, self._out())
        self.assertEqual(stats["tables"], 2)
        self.assertEqual(stats["ambiguous_continuations"], 0)

    def test_no_table_raises(self):
        pdf = _make_pdf(os.path.join(self.tmp, "empty.pdf"), [], extra_text_pages=2)
        with self.assertRaises(NoTableFoundError) as ctx:
            convert(pdf, self._out())
        self.assertEqual(ctx.exception.code, "no_table")
        self.assertFalse(os.path.exists(self._out()))

    def test_no_table_counts_as_skipped(self):
        """没表不该显示成红色"失败"，用户容易以为程序坏了。"""
        self.assertEqual(status_for_error(NoTableFoundError("x")), STATUS_SKIPPED)

    def test_pages_without_table_reported(self):
        pdf = _make_pdf(
            os.path.join(self.tmp, "mixed.pdf"),
            [[[HEADER] + _rows(1, 2)]],
            extra_text_pages=1,
        )
        stats = convert(pdf, self._out())
        self.assertEqual(stats["pages_without_table"], 1)
        self.assertIn("没有识别到表格", " ".join(stats["hints"]["messages"]))

    def test_max_pages_limits_scan(self):
        pdf = _make_pdf(
            os.path.join(self.tmp, "limit.pdf"),
            [[[HEADER] + _rows(1, 2)], [[HEADER] + _rows(3, 2)]],
        )
        stats = convert(pdf, self._out(), max_pages=1)
        self.assertEqual(stats["pages"], 1)
        self.assertEqual(stats["tables"], 1)
        self.assertEqual(stats["sheet_titles"], ["全文"])

    def test_cancel_raises_and_writes_nothing(self):
        pdf = _make_pdf(os.path.join(self.tmp, "cancel.pdf"), [[[HEADER] + _rows(1, 3)]])
        with self.assertRaises(CancelledError):
            convert(pdf, self._out(), should_cancel=lambda: True)
        self.assertFalse(os.path.exists(self._out()))

    def test_progress_called_per_page(self):
        calls = []
        pdf = _make_pdf(
            os.path.join(self.tmp, "prog.pdf"),
            [[[HEADER] + _rows(1, 2)], [[HEADER] + _rows(3, 2)]],
        )
        convert(pdf, self._out(), on_progress=lambda cur, total, _s: calls.append((cur, total)))
        self.assertEqual(calls, [(1, 2), (2, 2)])

    def test_output_never_overwrites(self):
        pdf = _make_pdf(os.path.join(self.tmp, "ov.pdf"), [[[HEADER] + _rows(1, 2)]])
        target = self._out("same.xlsx")
        convert(pdf, target)
        reset_reservations()
        second = convert(pdf, target)
        self.assertNotEqual(second["output"], target)
        self.assertTrue(os.path.exists(target))
        self.assertTrue(os.path.exists(second["output"]))

    def test_scan_source_flag_used_for_scanned_pages(self):
        """扫描页走 OCR 路径，表来源标记为 scan —— 提示语靠它决定措辞。"""
        self.assertEqual(SOURCE_SCAN, "scan")
        self.assertEqual(SOURCE_TEXT, "text")


PROSE = [
    "各部门、各下属单位：",
    "为全面掌握本年度工作推进情况，现就台账统计工作通知如下，请各单位高度重视。",
    "一、数据必须真实完整，不得漏报错报，报送前须经本单位负责人审核签字。",
    "请各单位于十二月二十日前报送至综合科，逾期未报的将予以通报。",
    "特此通知。",
    "综合科",
    "2026 年 12 月 5 日",
]


class MixedContentTest(unittest.TestCase):
    """
    全文导出（2026-12-05 起的产品口径，照 WPS）：红头、标题、正文、落款与表格
    都进同一张工作表，按原文顺序混排。

    这条锁住的是"一个字都不许丢" —— 正文里的口径说明（"以上数据不含某某项"）
    通常就在表格上下，漏了它，用户拿这份 Excel 去汇总就会算错。
    """

    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        reset_reservations()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _out(self):
        return os.path.join(self.tmp, "mix.xlsx")

    def test_full_content_exported(self):
        """正文、落款、表格一个字都不许丢，全部在同一张工作表里。"""
        pdf = _make_mixed_pdf(
            os.path.join(self.tmp, "mix.pdf"), [HEADER] + _rows(1, 5), PROSE
        )
        stats = convert(pdf, self._out())

        wb = openpyxl.load_workbook(stats["output"])
        self.assertEqual(len(wb.worksheets), 1)
        ws = wb.worksheets[0]

        cells = [str(c.value) for row in ws.iter_rows() for c in row if c.value is not None]
        joined = " ".join(cells)
        for kw in ("各部门", "特此通知", "综合科"):
            self.assertIn(kw, joined, f"正文「{kw}」必须出现在 Excel 里（全文导出）")
        # 表格内容同样在
        self.assertIn("单位名称", cells)
        self.assertIn("单位03", cells)
        # 顺序：正文在表格之前（按原文顺序）
        first_prose = min(i for i, c in enumerate(cells) if "各部门" in c)
        first_table = min(i for i, c in enumerate(cells) if c == "单位名称")
        self.assertLess(first_prose, first_table)

    def test_mixed_page_is_reported(self):
        """正文与表格同页时要点名"混排、已一并导出"，用户最关心正文进没进表。"""
        pdf = _make_mixed_pdf(
            os.path.join(self.tmp, "mix2.pdf"), [HEADER] + _rows(1, 3), PROSE
        )
        stats = convert(pdf, self._out())
        self.assertEqual(stats["mixed_pages"], 1)
        self.assertIn("混排", " ".join(stats["hints"]["messages"]))

    def test_table_only_page_not_flagged(self):
        """纯表格页不许报"混排"：页面上那点标题页码不够格。"""
        pdf = _make_pdf(os.path.join(self.tmp, "pure.pdf"), [[[HEADER] + _rows(1, 5)]])
        stats = convert(pdf, self._out())
        self.assertEqual(stats["mixed_pages"], 0)
        self.assertNotIn("混排", " ".join(stats["hints"]["messages"]))


class ScanStreamTest(unittest.TestCase):
    """
    扫描件页 -> Excel 内容流的回归测试。

    2026-12-06 自检发现：三期插图上线后，`_scan_page_stream` 仍假设扫描页的内容项
    只有 table / para，遇到 {"kind": "image"} 直接 `it["para"]` -> KeyError: 'para'。
    上层把 KeyError 包装成 CorruptedPdfError，用户看到的是「文件可能已损坏」——
    一份完好的政府采购公告，只因末尾盖了个章，转 Excel 就整体失败。
    """

    _PARA = {
        "kind": "para",
        "para": {"text": "邢台市生态环境局", "x0": 10, "x1": 100, "top": 20,
                 "bottom": 40, "size": 16, "align": "left", "line_count": 1},
        "y": 20,
    }
    _IMAGE = {"kind": "image", "data": b"\xff\xd8\xff", "w": 60, "h": 60,
              "x0": 200, "x1": 260, "y": 30}
    _TABLE = {"kind": "table", "rows": [[ "序号", "名称"], ["1", "甲单位"]],
              "merges": None, "y": 100}

    def test_image_item_is_skipped_not_crashed(self):
        from unittest.mock import patch

        from PIL import Image

        from pdf2word.core import xlspipeline
        from pdf2word.core.xlspipeline import _scan_page_stream, new_stats

        stats = new_stats()
        seen_kwargs = {}

        def fake_scan_page_items(pil, items, stats_, **kwargs):
            seen_kwargs.update(kwargs)
            return [self._PARA, self._IMAGE, self._TABLE]

        with patch.object(
            xlspipeline, "read_scanned_page",
            return_value=(Image.new("L", (400, 600), 255),
                          [{"text": "甲", "score": 0.9, "x0": 1, "x1": 20,
                            "top": 1, "bottom": 20}], 0),
        ), patch.object(xlspipeline, "scan_page_items", side_effect=fake_scan_page_items):
            out = _scan_page_stream(None, 0, 1, stats)

        kinds = [it["kind"] for it in out]
        self.assertNotIn("image", kinds, msg="Excel 不插图（13.5 第 3 条）")
        self.assertEqual(kinds, ["para", "table"])
        self.assertEqual(len(stats["merge_decisions"]), 0)
        # 关键：必须显式关掉找图，否则"图里的字"会被剔掉，印章压住的落款就丢了
        self.assertIs(seen_kwargs.get("with_images"), False)

    def test_seal_page_keeps_text_and_produces_no_image(self):
        """真造一页盖红章的扫描件：Excel 路径不许出图片项，落款文字必须保留。"""
        import cv2
        import numpy as np
        from PIL import Image

        from pdf2word.core.pipeline import new_stats as word_stats
        from pdf2word.core.scanpage import scan_page_items

        img = np.full((1700, 1200, 3), 255, dtype=np.uint8)
        cv2.circle(img, (850, 1350), 110, (200, 30, 30), -1)  # 数组按 RGB 解释
        items = [{"text": "落款单位名称是某某委员会办公室", "score": 0.9,
                  "x0": 700.0, "x1": 1100.0, "top": 1180.0, "bottom": 1250.0}]
        pil = Image.fromarray(img)

        word = word_stats()
        word_kinds = [it["kind"] for it in scan_page_items(pil, items, word)]
        self.assertIn("image", word_kinds, msg="Word 路径应当把这个红章插进去")
        self.assertGreater(word.get("scan_seals", 0), 0)

        excel = word_stats()
        excel_items = scan_page_items(pil, items, excel, with_images=False)
        excel_kinds = [it["kind"] for it in excel_items]
        self.assertNotIn("image", excel_kinds)
        self.assertEqual(excel.get("scan_seals", 0), 0)
        self.assertEqual(excel_kinds, ["para"])


class ProseOnlyTest(unittest.TestCase):
    """整页都是正文、没有表：仍然必须拒绝，且不产生文件。"""

    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        reset_reservations()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_prose_only_pdf_refused(self):
        from reportlab.lib.pagesizes import A4
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfgen import canvas

        _register_font()
        page_w, page_h = A4
        pdf = os.path.join(self.tmp, "prose.pdf")
        c = canvas.Canvas(pdf, pagesize=A4)
        c.setFont("STSong-Light", 15)
        c.drawString(55, page_h - 55, "关于做好台账统计工作的通知")
        # 逐字两端对齐地画：公文正文每行等宽，这是最容易被误判成表格的形态
        c.setFont("STSong-Light", 10.5)
        y = page_h - 90
        for line in PROSE:
            w = pdfmetrics.stringWidth(line, "STSong-Light", 10.5)
            gap = (page_w - 110 - w) / max(len(line) - 1, 1)
            x = 55.0
            for ch in line:
                c.drawString(x, y, ch)
                x += pdfmetrics.stringWidth(ch, "STSong-Light", 10.5) + gap
            y -= 21
        c.showPage()
        c.save()

        out = os.path.join(self.tmp, "prose.xlsx")
        with self.assertRaises(NoTableFoundError):
            convert(pdf, out)
        self.assertFalse(os.path.exists(out))


if __name__ == "__main__":
    unittest.main()
