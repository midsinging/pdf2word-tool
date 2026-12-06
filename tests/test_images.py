# -*- coding: utf-8 -*-
"""
插图的单测：pt→EMU 换算、超宽缩放、水印/小图/坏图的跳过、扫描件图块判定。

全部用构造数据（内存里画图），不依赖样本文件与 OCR 模型。
"""

from __future__ import annotations

import io
import os
import shutil
import tempfile
import unittest
from types import SimpleNamespace

import numpy as np
from docx import Document
from PIL import Image, ImageDraw

from pdf2word.core.docx_writer import content_width, new_document, write_image
from pdf2word.core.images import normalize, page_images
from pdf2word.core.pipeline import new_stats
from pdf2word.core.scan_images import find_scan_pictures


def _png(width: int, height: int, color=(200, 30, 30)) -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (width, height), color).save(buf, format="PNG")
    return buf.getvalue()


def _fake_pdf_page(mapping) -> SimpleNamespace:
    """冒充 pypdf 的页：只要 .images 里有 name / data 就够。"""
    return SimpleNamespace(images=[SimpleNamespace(name=k, data=v) for k, v in mapping.items()])


def _fake_plumber_page(images, chars=(), width=595.0, height=842.0) -> SimpleNamespace:
    return SimpleNamespace(images=images, chars=list(chars), width=width, height=height)


def _img_entry(name, x0, top, x1, bottom) -> dict:
    return {"name": name, "x0": x0, "top": top, "x1": x1, "bottom": bottom}


class TestWriteImage(unittest.TestCase):
    def setUp(self):
        self.doc = new_document()
        self.stats = new_stats()

    def _shape(self):
        # python-docx 的 inline_shapes 在部分版本里不可迭代，统一按索引取
        return self.doc.inline_shapes[0]

    def test_pt_to_emu_is_one_to_one(self):
        """bbox 是 300×150pt，插进去就该是 300×150pt（Word 内部 EMU 换算不丢精度）。"""
        ok = write_image(
            self.doc,
            {"data": _png(600, 300), "w": 300.0, "h": 150.0, "x0": 148.0, "x1": 448.0},
            self.stats,
            595.0,
        )
        self.assertTrue(ok)
        self.assertEqual(len(self.doc.inline_shapes), 1)
        self.assertAlmostEqual(self._shape().width.pt, 300.0, places=1)
        self.assertAlmostEqual(self._shape().height.pt, 150.0, places=1)
        self.assertEqual(self.stats["images_added"], 1)

    def test_wider_than_body_shrinks_without_distortion(self):
        """超出正文宽 -> 等比缩到正文宽，宽高比不变（横竖比变了就是把图压扁了）。"""
        page_w = 595.0
        avail, _left, _right = content_width(self.doc, page_w)
        ok = write_image(
            self.doc,
            {"data": _png(2000, 500), "w": 2000.0, "h": 500.0, "x0": 10.0, "x1": 2010.0},
            self.stats,
            page_w,
        )
        self.assertTrue(ok)
        shape = self._shape()
        self.assertAlmostEqual(shape.width.pt, avail, places=1)
        self.assertAlmostEqual(shape.width.pt / shape.height.pt, 4.0, places=2)

    def test_bad_bytes_do_not_break_the_document(self):
        """解不开的字节：返回 False、记一次 write_error、不留空段落。"""
        ok = write_image(
            self.doc,
            {"data": b"not-an-image", "w": 100.0, "h": 100.0, "x0": 100.0, "x1": 200.0},
            self.stats,
            595.0,
        )
        self.assertFalse(ok)
        self.assertEqual(self.stats["images_added"], 0)
        self.assertEqual(self.stats["image_skip_reasons"].get("write_error"), 1)
        self.assertEqual(len(self.doc.paragraphs), 0)


class TestNormalize(unittest.TestCase):
    def test_png_kept_verbatim_when_small(self):
        """小 PNG（图表/截图）原样保留：重压会把细线糊掉，体积也没收益。"""
        raw = _png(64, 64)
        payload, pil, reason = normalize(raw)
        self.assertIsNone(reason)
        self.assertEqual(payload, raw)
        self.assertEqual(pil.size, (64, 64))

    def test_bad_bytes_returns_reason_not_exception(self):
        payload, pil, reason = normalize(b"\x00\x01\x02")
        self.assertIsNone(payload)
        self.assertIsNone(pil)
        self.assertEqual(reason, "undecodable")

    def test_big_png_compressed_to_jpeg(self):
        """大块 PNG 基本就是照片：压成 JPEG，长边也限住（主人要的是压缩形式）。"""
        buf = io.BytesIO()
        noise = np.random.randint(0, 255, (900, 1200, 3), dtype=np.uint8)
        Image.fromarray(noise).save(buf, format="PNG")
        payload, pil, reason = normalize(buf.getvalue())
        self.assertIsNone(reason)
        self.assertEqual(payload[:2], b"\xff\xd8")  # JPEG SOI
        self.assertLessEqual(max(pil.size), 1600)


class TestPageImages(unittest.TestCase):
    def test_tiny_image_is_skipped(self):
        page = _fake_plumber_page([_img_entry("FormXob.a", 10, 10, 14, 40)])
        reasons = {}
        out = page_images(page, _fake_pdf_page({"FormXob.a.png": _png(20, 300)}), reasons=reasons)
        self.assertEqual(out, [])
        self.assertEqual(reasons["too_small"], 1)

    def test_low_pixel_area_is_skipped(self):
        """外接矩形够大但像素太小（扫描件被压过）= 糊图，插进去没意义。"""
        page = _fake_plumber_page([_img_entry("FormXob.b", 100, 100, 300, 200)])
        reasons = {}
        out = page_images(page, _fake_pdf_page({"FormXob.b.png": _png(10, 5)}), reasons=reasons)
        self.assertEqual(out, [])
        self.assertEqual(reasons["too_small"], 1)

    def test_watermark_covering_page_with_text_is_skipped(self):
        page = _fake_plumber_page(
            [_img_entry("FormXob.c", 0, 0, 595, 842)],
            chars=[{"x0": 10, "x1": 20, "top": 10, "bottom": 20} for _ in range(10)],
        )
        reasons = {}
        out = page_images(page, _fake_pdf_page({"FormXob.c.png": _png(600, 800)}), reasons=reasons)
        self.assertEqual(out, [])
        self.assertEqual(reasons["watermark"], 1)

    def test_normal_picture_is_kept_with_bbox(self):
        img = _png(600, 300)
        page = _fake_plumber_page([_img_entry("FormXob.d", 133.0, 267.0, 462.3, 457.0)])
        out = page_images(page, _fake_pdf_page({"FormXob.d.png": img}))
        self.assertEqual(len(out), 1)
        self.assertAlmostEqual(out[0]["w"], 329.3, places=1)
        self.assertAlmostEqual(out[0]["h"], 190.0, places=1)

    def test_undecodable_image_counted_not_raised(self):
        page = _fake_plumber_page([_img_entry("FormXob.e", 100, 100, 400, 400)])
        reasons = {}
        out = page_images(page, _fake_pdf_page({"FormXob.e.png": b"broken"}), reasons=reasons)
        self.assertEqual(out, [])
        self.assertEqual(reasons["undecodable"], 1)


def _synthetic_scan():
    """白底页 + 一块噪声照片 + 一个红章 + 若干"文字块"。"""
    arr = np.full((900, 700, 3), 255, np.uint8)
    rng = np.random.default_rng(7)
    arr[100:400, 80:480] = rng.integers(40, 220, (300, 400, 3), dtype=np.uint8)

    pil = Image.fromarray(arr)
    d = ImageDraw.Draw(pil)
    d.ellipse([300, 600, 480, 780], outline=(200, 40, 40), width=12)
    return pil


class TestScanPictures(unittest.TestCase):
    def test_photo_and_seal_found_and_their_text_removed(self):
        pil = _synthetic_scan()
        items = [
            {"text": "照片下的说明", "x0": 100, "x1": 460, "top": 300, "bottom": 340},  # 落在照片里
            {"text": "2026年10月19日", "x0": 290, "x1": 520, "top": 680, "bottom": 720},  # 压着章
            {"text": "与图无关的正文", "x0": 80, "x1": 600, "top": 850, "bottom": 880},
        ]
        stats = new_stats()
        pics, kept = find_scan_pictures(pil, items, stats=stats)
        kinds = sorted(p["kind"] for p in pics)
        self.assertEqual(kinds, ["photo", "seal"])
        self.assertEqual(stats["scan_photos"], 1)
        self.assertEqual(stats["scan_seals"], 1)
        self.assertEqual([k["text"] for k in kept], ["与图无关的正文"])

        # 印章的裁切框要把压着的整行并进来，否则落款字会被切掉半截
        seal = next(p for p in pics if p["kind"] == "seal")
        self.assertLessEqual(seal["rect"][0], 290)
        self.assertGreaterEqual(seal["rect"][2], 520)
        # 压成 JPEG，体积受控
        self.assertTrue(seal["data"].startswith(b"\xff\xd8"))

    def test_red_text_line_is_not_a_seal(self):
        """红头那种"一行红字"不能被当成章：它的 bbox 会被一整行文字的框盖住。"""
        arr = np.full((400, 600, 3), 255, np.uint8)
        arr[100:180, 80:520] = (200, 40, 40)
        pil = Image.fromarray(arr)
        items = [{"text": "红头标题", "x0": 80, "x1": 520, "top": 100, "bottom": 180}]
        pics, _kept = find_scan_pictures(pil, items, stats=new_stats())
        self.assertEqual(pics, [])

    def test_empty_page_returns_nothing(self):
        pics, kept = find_scan_pictures(Image.new("RGB", (700, 900), "white"), [], stats=new_stats())
        self.assertEqual(pics, [])
        self.assertEqual(kept, [])

    def test_crop_failure_keeps_text_instead_of_dropping_silently(self):
        """
        裁图失败时，落在图里的文字必须留在 kept 里（2026-12-06 自查）。

        早先「先从 kept 剔字、再裁图」，裁图一失败：图被丢弃（data=None 不返回），
        字也已经从 kept 里剔掉 —— 两头都没了，一行字静默消失。
        图里的字随图走的前提是**图真的随行**；图没走成，字就得留下。
        """
        from unittest import mock

        from pdf2word.core import scan_images

        pil = _synthetic_scan()
        items = [
            {"text": "照片下的说明", "x0": 100, "x1": 460, "top": 300, "bottom": 340},
            {"text": "与图无关的正文", "x0": 80, "x1": 600, "top": 850, "bottom": 880},
        ]
        with mock.patch.object(
            scan_images, "_crop_jpeg", side_effect=OSError("disk full")
        ):
            pics, kept = find_scan_pictures(pil, items, stats=new_stats())

        self.assertEqual(pics, [], "裁不出数据的图不该出现在返回里")
        self.assertIn(
            "照片下的说明", [k["text"] for k in kept],
            "图没插成，图里的字却从文字流里消失了 —— 静默丢字",
        )
        self.assertIn("与图无关的正文", [k["text"] for k in kept])


class TestHintsForImages(unittest.TestCase):
    def test_hint_reports_counts_and_reasons(self):
        from pdf2word.core.hints import build_hints

        stats = new_stats()
        stats["images_added"] = 3
        stats["scan_seals"] = 1
        stats["image_skip_reasons"] = {"watermark": 2, "too_small": 1}
        stats["images_skipped"] = 3
        messages = " ".join(build_hints(stats).messages)
        self.assertIn("已插入 3 张图片", messages)
        self.assertIn("1 个印章", messages)
        self.assertIn("水印/底图 2 张", messages)

    def test_text_page_without_images_stays_silent(self):
        from pdf2word.core.hints import build_hints

        self.assertEqual(build_hints(new_stats()).messages, [])


class TestImageSource(unittest.TestCase):
    """
    取图通道（core.pipeline.PageImageSource）的两条硬要求：

      1. 「仅限制编辑」的加密 PDF（所有者密码有、用户密码为空）必须能取图 ——
         预检不需要密码就能打开它，早先这里把"没有密码"直接判死，
         导致整份文件的内嵌图被全部丢弃（2026-12-06 实测复现）。
      2. 取图通道真的不可用时，必须留下跳过原因，不许静默 ——
         用户拿到一份一张图都没有的 docx，提示语却什么都不说。
    """

    @staticmethod
    def _build_pdf(path: str, owner_encrypted: bool) -> None:
        """造一份「文字版 + 带内嵌图」的 PDF；可选仅所有者密码加密。"""
        import zlib

        from pypdf import PdfWriter
        from pypdf.generic import (
            DecodedStreamObject,
            DictionaryObject,
            NameObject,
            NumberObject,
            StreamObject,
        )

        img = Image.new("RGB", (400, 300), (255, 255, 255))
        ImageDraw.Draw(img).rectangle([20, 20, 380, 280], outline=(0, 0, 0), width=8)
        buf = io.BytesIO()
        img.save(buf, format="PNG")

        writer = PdfWriter()
        page = writer.add_blank_page(width=595, height=842)
        xobj = DecodedStreamObject()
        xobj.set_data(zlib.compress(buf.getvalue()))
        for key, value in (
            ("/Type", NameObject("/XObject")),
            ("/Subtype", NameObject("/Image")),
            ("/Width", NumberObject(400)),
            ("/Height", NumberObject(300)),
            ("/ColorSpace", NameObject("/DeviceRGB")),
            ("/BitsPerComponent", NumberObject(8)),
            ("/Filter", NameObject("/FlateDecode")),
        ):
            xobj[NameObject(key)] = value
        page[NameObject("/Resources")] = DictionaryObject(
            {NameObject("/XObject"): DictionaryObject({NameObject("/Im0"): writer._add_object(xobj)})}
        )
        font = DictionaryObject(
            {
                NameObject("/Type"): NameObject("/Font"),
                NameObject("/Subtype"): NameObject("/Type1"),
                NameObject("/BaseFont"): NameObject("/Helvetica"),
            }
        )
        page[NameObject("/Resources")][NameObject("/Font")] = DictionaryObject(
            {NameObject("/F1"): writer._add_object(font)}
        )
        content = StreamObject()
        content.set_data(
            b"BT /F1 14 Tf 72 760 Td (text page with an embedded figure) Tj ET "
            b"q 300 0 0 225 100 400 cm /Im0 Do Q"
        )
        page[NameObject("/Contents")] = writer._add_object(content)
        if owner_encrypted:
            writer.encrypt(user_password="", owner_password="ownerpass", algorithm="RC4-128")
        with open(path, "wb") as f:
            writer.write(f)

    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_imgsrc_")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_owner_password_only_pdf_still_yields_pages(self):
        """用户密码为空的加密件，取图通道必须照常给出页面对象。"""
        from pdf2word.core.pipeline import PageImageSource

        plain = os.path.join(self.tmp, "plain.pdf")
        enc = os.path.join(self.tmp, "owner.pdf")
        self._build_pdf(plain, owner_encrypted=False)
        self._build_pdf(enc, owner_encrypted=True)

        src = PageImageSource(enc, password=None)  # 预检不需要密码 -> password 是 None
        page = src.page(0)
        self.assertIsNotNone(page, "仅所有者密码的加密件被误判成取不到图")
        self.assertFalse(src._failed)

    def test_unavailable_source_reports_a_reason(self):
        """取图通道不可用时要给出原因，供上层记进 image_skip_reasons。"""
        from pdf2word.core.pipeline import PageImageSource

        broken = os.path.join(self.tmp, "broken.pdf")
        with open(broken, "wb") as f:
            f.write(b"not a pdf at all")

        src = PageImageSource(broken, password=None)
        self.assertIsNone(src.page(0))
        self.assertTrue(src._failed)
        self.assertEqual(src.failure_reason, "source_unavailable")

    def test_convert_records_reason_instead_of_dropping_silently(self):
        """通道不可用时 convert() 必须把原因记进 stats，提示语才说得出"为什么没图"。"""
        from unittest import mock

        from pdf2word.core import pipeline

        pdf = os.path.join(self.tmp, "with_image.pdf")
        self._build_pdf(pdf, owner_encrypted=False)

        with mock.patch.object(pipeline.PageImageSource, "page", return_value=None):
            stats = pipeline.convert(pdf, os.path.join(self.tmp, "out.docx"), skip_probe=True)

        reasons = stats.get("image_skip_reasons") or {}
        self.assertIn(
            "source_unavailable", reasons,
            "取图通道不可用却没记原因 —— 用户会拿到一份没图又没解释的 docx",
        )

    def test_reason_label_is_user_readable(self):
        """新原因必须有人话标签，否则提示语会直接吐出英文键名。"""
        from pdf2word.core.images import REASON_LABELS

        self.assertIn("source_unavailable", REASON_LABELS)


if __name__ == "__main__":
    unittest.main()
