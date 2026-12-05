# -*- coding: utf-8 -*-
"""
横版页面输出测试：横版页（含转正后横版的扫描件）进横节，竖版页进竖节。

背景：横版附件表挤在竖版 Word 页面上会缩成一团（真实公文 20 列明细表每格
不足半厘米）。照示例公文的做法，横版内容的页面在 Word 里横过来放，
与竖版正文混排时各按各的方向（分节，不是整篇翻转）。

全部离屏、构造数据，不跑 OCR 模型。
"""

from __future__ import annotations

import os
import tempfile
import unittest
from types import SimpleNamespace
from unittest import mock

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from docx import Document as DocxDocument
from docx.enum.section import WD_ORIENT
from PIL import Image
import numpy as np
from reportlab.lib.pagesizes import A4, landscape as landscape_size
from reportlab.pdfgen import canvas

from pdf2word.core.docx_writer import PageSections, new_document, set_section_landscape
from pdf2word.core.hints import build_hints
from pdf2word.core.pipeline import _media_landscape, convert, new_stats
from pdf2word.core import scanpage


def _pdf(path: str, pagesizes) -> str:
    """每页画两行文字的最小 PDF，pagesizes 逐页给纸张方向。"""
    c = canvas.Canvas(path)
    for i, size in enumerate(pagesizes):
        c.setPageSize(size)
        c.setFont("Helvetica", 12)
        c.drawString(72, size[1] - 72, f"page {i + 1} orientation sample text")
        c.drawString(72, size[1] - 100, "second line of sample body text here")
        c.showPage()
    c.save()
    return path


def _orientations(docx_path: str):
    doc = DocxDocument(docx_path)
    return [int(s.orientation) for s in doc.sections], doc


class PageSectionsTest(unittest.TestCase):
    def test_first_portrait_keeps_default(self):
        doc = new_document()
        PageSections(doc).begin(False)
        self.assertEqual(len(doc.sections), 1)
        sec = doc.sections[0]
        self.assertEqual(int(sec.orientation), int(WD_ORIENT.PORTRAIT))
        self.assertLessEqual(sec.page_width, sec.page_height)

    def test_first_landscape_swaps_wh(self):
        doc = new_document()
        PageSections(doc).begin(True)
        sec = doc.sections[0]
        self.assertEqual(int(sec.orientation), int(WD_ORIENT.LANDSCAPE))
        self.assertGreater(sec.page_width, sec.page_height)

    def test_switch_to_landscape_adds_section(self):
        doc = new_document()
        ps = PageSections(doc)
        ps.begin(False)
        ps.begin(True)
        self.assertEqual(len(doc.sections), 2)
        orients = [int(s.orientation) for s in doc.sections]
        self.assertEqual(orients, [int(WD_ORIENT.PORTRAIT), int(WD_ORIENT.LANDSCAPE)])
        self.assertGreater(doc.sections[1].page_width, doc.sections[1].page_height)

    def test_same_orientation_only_page_breaks(self):
        doc = new_document()
        ps = PageSections(doc)
        ps.begin(True)
        ps.begin(True)
        ps.begin(True)
        self.assertEqual(len(doc.sections), 1)

    def test_portrait_landscape_portrait(self):
        doc = new_document()
        ps = PageSections(doc)
        for land in (False, True, False):
            ps.begin(land)
        orients = [int(s.orientation) for s in doc.sections]
        self.assertEqual(
            orients,
            [int(WD_ORIENT.PORTRAIT), int(WD_ORIENT.LANDSCAPE), int(WD_ORIENT.PORTRAIT)],
        )
        for sec, land in zip(doc.sections, (False, True, False)):
            if land:
                self.assertGreater(sec.page_width, sec.page_height)
            else:
                self.assertLess(sec.page_width, sec.page_height)

    def test_set_section_landscape_is_idempotent(self):
        doc = new_document()
        sec = doc.sections[0]
        set_section_landscape(sec, True)
        w, h = sec.page_width, sec.page_height
        set_section_landscape(sec, True)  # 已是横版就别再换
        self.assertEqual((sec.page_width, sec.page_height), (w, h))
        set_section_landscape(sec, False)
        self.assertLess(sec.page_width, sec.page_height)


class MediaLandscapeTest(unittest.TestCase):
    def test_plain_pages(self):
        self.assertFalse(_media_landscape(SimpleNamespace(width=595, height=842, rotation=0)))
        self.assertTrue(_media_landscape(SimpleNamespace(width=842, height=595, rotation=0)))

    def test_rotation_90_flips(self):
        self.assertTrue(_media_landscape(SimpleNamespace(width=595, height=842, rotation=90)))
        self.assertFalse(_media_landscape(SimpleNamespace(width=842, height=595, rotation=270)))

    def test_rotation_180_keeps(self):
        self.assertFalse(_media_landscape(SimpleNamespace(width=595, height=842, rotation=180)))


class ConvertMixedOrientationTest(unittest.TestCase):
    """端到端：竖/横/竖三页文字版 PDF，docx 节方向跟着纸张走。"""

    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.addCleanup(lambda: __import__("shutil").rmtree(self.tmp, ignore_errors=True))

    def test_mixed_sections(self):
        src = os.path.join(self.tmp, "mix.pdf")
        _pdf(src, [A4, landscape_size(A4), A4])
        out = os.path.join(self.tmp, "out.docx")
        stats = convert(src, out, skip_probe=True)
        self.assertEqual(stats["landscape_pages"], 1)

        orients, doc = _orientations(stats["output"])
        self.assertEqual(
            orients,
            [int(WD_ORIENT.PORTRAIT), int(WD_ORIENT.LANDSCAPE), int(WD_ORIENT.PORTRAIT)],
        )
        # 三页内容都在（每页两行字；合并后空格会被吃掉，按无空格找）
        text = "\n".join(p.text for p in doc.paragraphs).replace(" ", "")
        for n in (1, 2, 3):
            self.assertIn(f"page{n}", text)

    def test_consecutive_landscape_share_one_section(self):
        src = os.path.join(self.tmp, "land2.pdf")
        _pdf(src, [landscape_size(A4), landscape_size(A4)])
        out = os.path.join(self.tmp, "out2.docx")
        stats = convert(src, out, skip_probe=True)
        self.assertEqual(stats["landscape_pages"], 2)

        orients, _ = _orientations(stats["output"])
        self.assertEqual(orients, [int(WD_ORIENT.LANDSCAPE)])

    def test_all_portrait_unchanged(self):
        src = os.path.join(self.tmp, "port.pdf")
        _pdf(src, [A4, A4])
        out = os.path.join(self.tmp, "out3.docx")
        stats = convert(src, out, skip_probe=True)
        self.assertEqual(stats["landscape_pages"], 0)
        orients, _ = _orientations(stats["output"])
        self.assertEqual(orients, [int(WD_ORIENT.PORTRAIT)])


class ScannedOrientationTest(unittest.TestCase):
    """扫描件：横竖以转正后的图为准，mock 掉 OCR 不跑模型。"""

    def setUp(self):
        self.doc = new_document()
        self.stats = new_stats()
        self.sections = PageSections(self.doc)

    def _fake_pil(self, landscape: bool):
        w, h = (800, 400) if landscape else (400, 800)
        return Image.fromarray(np.full((h, w), 255, dtype=np.uint8))

    def test_rotated_to_landscape_reported(self):
        with mock.patch.object(
            scanpage, "read_scanned_page",
            return_value=(self._fake_pil(True), [], -90),
        ):
            land = scanpage.convert_scanned_page(
                None, 0, self.doc, self.stats, self.sections
            )
        self.assertTrue(land)
        self.assertTrue(self.sections.current)
        self.assertEqual(int(self.doc.sections[0].orientation), int(WD_ORIENT.LANDSCAPE))

    def test_portrait_scan_keeps_portrait(self):
        with mock.patch.object(
            scanpage, "read_scanned_page",
            return_value=(self._fake_pil(False), [], 0),
        ):
            land = scanpage.convert_scanned_page(
                None, 0, self.doc, self.stats, self.sections
            )
        self.assertFalse(land)
        self.assertEqual(int(self.doc.sections[0].orientation), int(WD_ORIENT.PORTRAIT))

    def test_orientation_switch_writes_to_right_section(self):
        """竖页后接转正成横版的页：内容必须落进新的横节里。"""
        with mock.patch.object(
            scanpage, "read_scanned_page",
            return_value=(self._fake_pil(False), [], 0),
        ):
            scanpage.convert_scanned_page(None, 0, self.doc, self.stats, self.sections)
        with mock.patch.object(
            scanpage, "read_scanned_page",
            return_value=(self._fake_pil(True), [], -90),
        ):
            scanpage.convert_scanned_page(None, 1, self.doc, self.stats, self.sections)
        self.assertEqual(len(self.doc.sections), 2)
        orients = [int(s.orientation) for s in self.doc.sections]
        self.assertEqual(orients, [int(WD_ORIENT.PORTRAIT), int(WD_ORIENT.LANDSCAPE)])


class HintsTest(unittest.TestCase):
    def test_landscape_message(self):
        stats = new_stats()
        stats.update(
            {
                "scanned_pages": 2,
                "landscape_pages": 2,
                "ocr_avg": 0.85,
                "photo_avg": 0.02,
            }
        )
        msgs = " ".join(build_hints(stats).messages)
        self.assertIn("横版页面", msgs)
        self.assertIn("2 页", msgs)

    def test_no_landscape_no_message(self):
        stats = new_stats()
        stats.update({"scanned_pages": 1, "ocr_avg": 0.85, "photo_avg": 0.02})
        msgs = " ".join(build_hints(stats).messages)
        self.assertNotIn("横版", msgs)


if __name__ == "__main__":
    unittest.main()
