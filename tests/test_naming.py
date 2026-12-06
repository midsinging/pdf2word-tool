# -*- coding: utf-8 -*-
"""输出命名规则测试：核心是"绝不覆盖已有文件"。"""

from __future__ import annotations

import os
import shutil
import tempfile
import threading
import unittest

from pdf2word.infra import naming


class NamingTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="pdf2word_naming_")
        naming.reset_reservations()

    def tearDown(self):
        naming.reset_reservations()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _touch(self, name: str) -> str:
        path = os.path.join(self.tmp, name)
        with open(path, "w", encoding="utf-8") as f:
            f.write("x")
        return path

    def test_first_output_uses_plain_name(self):
        src = self._touch("报告.pdf")
        out = naming.reserve_output_path(src, self.tmp)
        self.assertEqual(os.path.basename(out), "报告.docx")

    def test_existing_file_is_never_overwritten(self):
        src = self._touch("报告.pdf")
        existing = self._touch("报告.docx")
        with open(existing, "w", encoding="utf-8") as f:
            f.write("原有内容")

        out = naming.reserve_output_path(src, self.tmp)
        self.assertEqual(os.path.basename(out), "报告(1).docx")
        # 原文件内容必须没被动过
        with open(existing, encoding="utf-8") as f:
            self.assertEqual(f.read(), "原有内容")

    def test_sequence_skips_taken_numbers(self):
        src = self._touch("报告.pdf")
        for name in ("报告.docx", "报告(1).docx", "报告(2).docx"):
            self._touch(name)
        out = naming.reserve_output_path(src, self.tmp)
        self.assertEqual(os.path.basename(out), "报告(3).docx")

    def test_same_batch_same_name_gets_distinct_paths(self):
        """不同目录的同名 PDF 在同一批里不能撞到同一个输出文件。"""
        src_a = self._touch("报告.pdf")
        out_a = naming.reserve_output_path(src_a, self.tmp)
        out_b = naming.reserve_output_path(src_a, self.tmp)
        self.assertNotEqual(out_a, out_b)
        self.assertEqual(os.path.basename(out_b), "报告(1).docx")

    def test_output_dir_is_created(self):
        src = self._touch("报告.pdf")
        target = os.path.join(self.tmp, "子目录", "更深")
        out = naming.reserve_output_path(src, target)
        self.assertTrue(os.path.isdir(target))
        self.assertEqual(os.path.dirname(out), os.path.abspath(target))

    def test_release_frees_the_slot(self):
        src = self._touch("报告.pdf")
        first = naming.reserve_output_path(src, self.tmp)
        naming.release(first)
        second = naming.reserve_output_path(src, self.tmp)
        self.assertEqual(first, second)

    def test_resolve_before_save_reroutes_when_file_appears(self):
        """占位之后、写入之前被别的程序抢占了同名文件，必须换名字。"""
        src = self._touch("报告.pdf")
        reserved = naming.reserve_output_path(src, self.tmp)
        self.assertEqual(os.path.basename(reserved), "报告.docx")

        self._touch("报告.docx")  # 模拟被抢占
        final = naming.resolve_before_save(reserved)
        self.assertNotEqual(final, reserved)
        self.assertEqual(os.path.basename(final), "报告(1).docx")

    def test_resolve_before_save_does_not_stack_suffixes(self):
        """已经是 报告(1).docx 时再冲突，应变成 报告(2).docx 而不是 报告(1)(1).docx。"""
        src = self._touch("报告.pdf")
        self._touch("报告.docx")
        reserved = naming.reserve_output_path(src, self.tmp)
        self.assertEqual(os.path.basename(reserved), "报告(1).docx")

        self._touch("报告(1).docx")
        final = naming.resolve_before_save(reserved)
        self.assertEqual(os.path.basename(final), "报告(2).docx")

    def test_concurrent_reservation_never_collides(self):
        """
        -j N 并发时，同名 PDF 绝不能拿到同一个输出路径。

        2026-12-06 实测复现过：占位是"先查空闲、再登记"两步，中间没有锁，
        多个线程同时冲进来会都查到「报告.docx 空闲」并登记同一个名字，
        随后写盘互相覆盖 —— 违反"绝不覆盖已有文件"。
        """
        src = self._touch("报告.pdf")
        workers = 8
        barrier = threading.Barrier(workers)  # 让所有线程同一瞬间冲进 reserve
        results: list[str] = []
        guard = threading.Lock()

        def work():
            barrier.wait()
            path = naming.reserve_output_path(src, self.tmp)
            with guard:
                results.append(path)

        threads = [threading.Thread(target=work) for _ in range(workers)]
        for t in threads:
            t.start()
        for t in threads:
            t.join()

        self.assertEqual(len(results), workers)
        self.assertEqual(
            len(set(results)), workers, f"并发占位撞名了：{sorted(results)}"
        )

    def test_concurrent_reserve_path_never_collides(self):
        """拆分路径同理：多个分段同时占位也不能撞名（这条最危险，占完立刻写盘）。"""
        workers = 8
        barrier = threading.Barrier(workers)
        results: list[str] = []
        guard = threading.Lock()

        def work():
            barrier.wait()
            path = naming.reserve_path(self.tmp, "报告_第01-03页", ".pdf")
            with guard:
                results.append(path)

        threads = [threading.Thread(target=work) for _ in range(workers)]
        for t in threads:
            t.start()
        for t in threads:
            t.join()

        self.assertEqual(
            len(set(results)), workers, f"并发占位撞名了：{sorted(results)}"
        )


if __name__ == "__main__":
    unittest.main()
