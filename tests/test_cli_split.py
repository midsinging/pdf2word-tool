# -*- coding: utf-8 -*-
"""拆分命令行测试：参数校验、dry-run、真实写出与退出码。"""

from __future__ import annotations

import contextlib
import io
import os
import shutil
import tempfile
import unittest

from pypdf import PdfReader

from pdf2word.cli.split import main as split_main
from pdf2word.infra.naming import reset_reservations


def _make_pdf(path: str, pages: int = 11) -> str:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    c = canvas.Canvas(path, pagesize=A4)
    for n in range(1, pages + 1):
        c.drawString(72, 750, f"page {n}")
        c.showPage()
    c.save()
    return path


def run(args):
    """跑一次命令行，返回 (退出码, 标准输出)。"""
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        code = split_main(args)
    return code, out.getvalue()


class CliSplitTest(unittest.TestCase):
    def setUp(self):
        reset_reservations()
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_cli_split_")
        self.src = _make_pdf(os.path.join(self.tmp, "报告.pdf"))
        self.out = os.path.join(self.tmp, "out")

    def tearDown(self):
        reset_reservations()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_requires_a_rule(self):
        with self.assertRaises(SystemExit) as ctx:
            split_main([self.src, "--no-prompt"])
        self.assertEqual(ctx.exception.code, 2)

    def test_conflicting_rules_rejected(self):
        with self.assertRaises(SystemExit) as ctx:
            split_main([self.src, "--pages", "1-2", "--every", "3"])
        self.assertEqual(ctx.exception.code, 2)

    def test_missing_input_dir(self):
        code, output = run([os.path.join(self.tmp, "不存在"), "--pages", "1"])
        self.assertEqual(code, 2)
        self.assertIn("没有找到任何 PDF", output)

    def test_dry_run_writes_nothing(self):
        code, output = run([self.src, "--pages", "1-3,5", "-o", self.out, "--dry-run", "-q"])
        self.assertEqual(code, 0)
        self.assertIn("将拆出 2 份", output)
        self.assertFalse(os.path.exists(self.out), "dry-run 不该创建输出目录")

    def test_real_split_by_pages(self):
        code, output = run([self.src, "--pages", "1-3,5,6-11", "-o", self.out, "-q"])
        self.assertEqual(code, 0)
        self.assertIn("共拆出 3 份", output)
        self.assertEqual(
            sorted(os.listdir(self.out)),
            ["报告_第01-03页.pdf", "报告_第05页.pdf", "报告_第06-11页.pdf"],
        )
        self.assertEqual(len(PdfReader(os.path.join(self.out, "报告_第06-11页.pdf")).pages), 6)

    def test_real_split_by_every(self):
        code, _ = run([self.src, "--every", "5", "-o", self.out, "-q"])
        self.assertEqual(code, 0)
        self.assertEqual(len(os.listdir(self.out)), 3)

    def test_real_split_by_parts(self):
        code, _ = run([self.src, "--parts", "4", "-o", self.out, "-q"])
        self.assertEqual(code, 0)
        sizes = sorted(len(PdfReader(os.path.join(self.out, n)).pages) for n in os.listdir(self.out))
        self.assertEqual(sizes, [2, 3, 3, 3])

    def test_bad_spec_fails_but_batch_continues(self):
        """一个文件规则写错，不该让整批退出码变成 0。"""
        code, output = run([self.src, "--pages", "abc", "-o", self.out, "-q"])
        self.assertEqual(code, 1)
        self.assertIn("看不懂", output)

    def test_overshoot_is_reported_as_clamped(self):
        code, output = run(
            [self.src, "--pages", "1-999", "-o", self.out, "--report",
             os.path.join(self.tmp, "r.json"), "-q"]
        )
        self.assertEqual(code, 0)
        self.assertEqual(len(os.listdir(self.out)), 1)
        import json

        with open(os.path.join(self.tmp, "r.json"), encoding="utf-8") as f:
            data = json.load(f)
        self.assertEqual(data["results"][0]["stats"]["clamped"], 1)

    def test_report_json_shape(self):
        import json

        report = os.path.join(self.tmp, "r.json")
        code, _ = run([self.src, "--pages", "1", "-o", self.out, "--report", report, "-q"])
        self.assertEqual(code, 0)
        with open(report, encoding="utf-8") as f:
            data = json.load(f)
        self.assertEqual(data["ok"], 1)
        result = data["results"][0]
        self.assertEqual(result["stats"]["parts"], 1)
        self.assertTrue(result["stats"]["outputs"][0].endswith("报告_第01页.pdf"))

    def test_quiet_suppresses_progress_but_keeps_summary(self):
        code, output = run([self.src, "--pages", "1", "-o", self.out, "-q"])
        self.assertEqual(code, 0)
        self.assertNotIn("预检通过", output)
        self.assertIn("共拆出", output)


if __name__ == "__main__":
    unittest.main()
