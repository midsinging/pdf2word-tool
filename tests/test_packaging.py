# -*- coding: utf-8 -*-
"""交付包（免安装 zip）的收尾检查。

钉的是「清单与实物一致」：`scripts/make_zip.py` 里声明要打哪些说明文件，
盘上就必须真有这些文件、内容里必须留着 `{VERSION}` 占位、关键章节不能被删。

历史教训是本项目的常客：清单写了一处，实物在另一处，中间没人对过
（requirements 漏 openpyxl、样本清单被脚本冲掉，都是这个形状）。
"""

from __future__ import annotations

import re
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MAKE_ZIP = ROOT / "scripts" / "make_zip.py"
DOCS_DIR = ROOT / "docs"

from pdf2word import __version__  # noqa: E402

ZIP_PATH = ROOT / "dist" / f"PDF2Word-免安装版-v{__version__}-win64.zip"


def declared_docs() -> list[str]:
    """从 make_zip.py 里取出 DOCS 列表，不执行脚本（执行会真的打包）。"""
    text = MAKE_ZIP.read_text(encoding="utf-8")
    m = re.search(r"DOCS\s*=\s*\[(.*?)\]", text, re.S)
    if not m:
        raise AssertionError("make_zip.py 里找不到 DOCS 列表")
    return re.findall(r'"([^"]+)"', m.group(1))


class TestDocsDeclared(unittest.TestCase):
    def test_make_zip_declares_docs(self):
        names = declared_docs()
        self.assertGreaterEqual(len(names), 2, "说明文件清单至少要有使用说明和许可声明")

    def test_every_declared_doc_exists(self):
        missing = [n for n in declared_docs() if not (DOCS_DIR / n).is_file()]
        self.assertEqual(missing, [], f"make_zip.py 声明了但盘上没有：{missing}")

    def test_each_doc_keeps_version_placeholder(self):
        no_ph = [n for n in declared_docs() if "{VERSION}" not in (DOCS_DIR / n).read_text(encoding="utf-8")]
        self.assertEqual(no_ph, [], f"这些说明文件丢了 {{VERSION}} 占位，打包后版本号不会更新：{no_ph}")

    def test_user_guide_covers_the_misreadable_rules(self):
        """说明书必须写清最容易被当成 bug 的设计（2026-12-05 起是全文导出）。"""
        text = (DOCS_DIR / "使用说明.txt").read_text(encoding="utf-8")
        self.assertIn("全文导出", text, "转 Excel 是全文导出（照 WPS），必须写明")
        self.assertIn("一个字都不丢", text, "要明说正文/落款都在表里，否则用户会来问")
        self.assertIn("已知边界", text, "已知边界章节不能省，否则用户会把边界当缺陷")

    def test_license_notice_covers_lgpl_and_agpl(self):
        text = (DOCS_DIR / "第三方许可与版权声明.txt").read_text(encoding="utf-8")
        self.assertIn("LGPL-3.0", text, "PySide6 是 LGPL-3.0，必须声明")
        self.assertIn("PySide6", text)
        self.assertIn("AGPL", text, "必须写明回避 AGPL 组件")


class TestBuiltZip(unittest.TestCase):
    """zip 存在时才有意义；没打包过就跳过，不让单测依赖构建产物。"""

    def setUp(self):
        if not ZIP_PATH.is_file():
            self.skipTest(f"未打包，跳过：{ZIP_PATH.name}")

    @staticmethod
    def _root_txt(z: zipfile.ZipFile) -> list[str]:
        """只看 zip 根下的说明文本（PDF2Word/xxx.txt），不碰 _internal 里的第三方 readme。"""
        return [n for n in z.namelist() if n.count("/") == 1 and n.endswith(".txt")]

    def test_docs_are_in_zip(self):
        with zipfile.ZipFile(ZIP_PATH) as z:
            names = set(z.namelist())
            for doc in ["使用说明.txt", "第三方许可与版权声明.txt"]:
                self.assertIn(f"PDF2Word/{doc}", names, f"交付包里缺 {doc}")

    def test_version_placeholder_replaced_in_zip(self):
        with zipfile.ZipFile(ZIP_PATH) as z:
            for name in self._root_txt(z):
                data = z.read(name).decode("utf-8-sig")
                self.assertNotIn("{VERSION}", data, f"{name} 里的版本占位没被替换")

    def test_docs_are_readable_by_notepad(self):
        """utf-8-sig：Windows 记事本靠 BOM 判断编码，没有 BOM 中文会乱码。"""
        with zipfile.ZipFile(ZIP_PATH) as z:
            names = self._root_txt(z)
            self.assertGreaterEqual(len(names), 2, "zip 根下应有两份说明文本")
            for name in names:
                self.assertEqual(z.read(name)[:3], b"\xef\xbb\xbf", f"{name} 缺 UTF-8 BOM")


if __name__ == "__main__":
    unittest.main()
