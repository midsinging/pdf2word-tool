# -*- coding: utf-8 -*-
"""把 dist/PDF2Word 打成免安装 zip（结构：zip 根下 PDF2Word/…）。

除了 PyInstaller 的产物，还会把 docs/ 下的两份说明文本一并放进 zip 根：
    使用说明.txt
    第三方许可与版权声明.txt
这两份文件里的 {VERSION} 会被替换成当前版本号，避免说明与程序对不上。

用法：
    python scripts/make_zip.py                     # 版本号自动取 pdf2word.__version__
    python scripts/make_zip.py <导出目录> <zip路径>  # 手工指定
"""

import os
import sys
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from pdf2word import __version__  # noqa: E402

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCS = [
    "使用说明.txt",
    "第三方许可与版权声明.txt",
]

src = sys.argv[1] if len(sys.argv) > 1 else "dist/PDF2Word"
out = (
    sys.argv[2]
    if len(sys.argv) > 2
    else f"dist/PDF2Word-免安装版-v{__version__}-win64.zip"
)

if not os.path.isdir(src):
    sys.exit(f"找不到导出目录：{src}（先运行 PyInstaller）")

# 说明文本必须存在，缺了就报错 —— 交付包里缺说明书是「静默降级」，不能容忍
for name in DOCS:
    path = os.path.join(HERE, "docs", name)
    if not os.path.isfile(path):
        sys.exit(f"缺少说明文件：{path}")

if os.path.exists(out):
    os.remove(out)

count = 0
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
    for root, _dirs, files in os.walk(src):
        for name in sorted(files):
            path = os.path.join(root, name)
            arc = os.path.join("PDF2Word", os.path.relpath(path, src)).replace(os.sep, "/")
            z.write(path, arc)
            count += 1

    # 说明文本放 zip 根（和 exe 同级），用 utf-8-sig 写，Windows 记事本直接能看
    for name in DOCS:
        path = os.path.join(HERE, "docs", name)
        with open(path, "r", encoding="utf-8") as f:
            text = f.read().replace("{VERSION}", __version__)
        z.writestr(f"PDF2Word/{name}", text.encode("utf-8-sig"))
        count += 1

print("entries", count, "size MB", round(os.path.getsize(out) / 1024 / 1024, 1))
print("out", out)
