# PDF 工具 (PDF Tool)

Windows 桌面小工具，**全程本地离线**：把 PDF 转成可编辑的 Word、按规则拆分 PDF、
把 PDF 里的表格导成 Excel。不联网、不需要账号、OCR 模型内置、完全免费。

> A local, offline Windows desktop tool: PDF → editable Word, PDF splitting, and
> PDF tables → Excel. No network, no account, OCR models bundled.

三条产品线：

| 功能 | 产物 | 说明 |
|---|---|---|
| PDF 转 Word | `.docx` | 文字版按版面重排；扫描件自动 OCR；加密件可输密码；整页两栏按栏读序还原 |
| PDF 拆分 | 多个 `.pdf` | 按页码范围 / 每 N 页一份 / 均分成 N 份，页面原样搬运不重新渲染 |
| PDF 表格转 Excel | `.xlsx` | 一表一个工作表，表头加粗冻结、自动筛选、列宽自适应；跨页续表可自动合并 |

## 下载

到 [Releases](../../releases) 下载 `PDF2Word-免安装版-vX.Y.Z-win64.zip`，解压后双击
`PDF2Word.exe` 即可。免安装、不写注册表。

首次启动约 3~5 秒，是在载入 OCR 模型。若被杀毒软件拦截，通常是 PyInstaller 的启发式误报
（程序全程离线、不上传任何文件）。

## 从源码运行

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python gui_main.py
```

要求 Python 3.10+。依赖全部为 MIT / BSD / Apache-2.0 / LGPL，可自由分发。

## 命令行

```bash
python -m pdf2word       输入.pdf [-o 输出目录]      # 转 Word
python -m pdf2word split 输入.pdf --every 5          # 每 5 页一份
python -m pdf2word split 输入.pdf --ranges 1-3,5-8   # 指定页码范围
python -m pdf2word xlsx  输入.pdf [--no-merge]       # 转 Excel
```

`--no-merge` 关掉跨页续表合并。其余参数见 `--help`。

## 打包成免安装 zip

```bash
pip install pyinstaller
python -m PyInstaller pdf2word.spec --noconfirm    # 产物在 dist/PDF2Word/
python scripts/make_zip.py                        # 打成 zip，版本号自动取 __version__
```

`make_zip.py` 会把 `docs/` 下的使用说明与许可声明一并放进 zip 根，缺文件会直接报错退出。

## 测试

```bash
python -m unittest discover -s tests -p "test_*.py"    # 291 项，约 5 秒
```

单测不依赖样本文件（都是构造数据），clone 下来就能跑。

样本验收需要先生成样本：

```bash
python scripts/make_samples.py                     # 生成合成样本（几十秒）
python scripts/run_acceptance.py                   # 转 Word 验收，17 个样本
python scripts/run_xlsx_acceptance.py              # 转 Excel 验收，12 个用例
```

想接入自己的真实文件做回归：把 `local_samples.example.json` 复制成 `local_samples.json`
并填路径。该文件已被 `.gitignore` 排除，不会进仓库（路径里常有个人信息）。

## 已知限制

这些都是刻意取舍，不是待修的 bug：

| 限制 | 现状 |
|---|---|
| 扫描件的合并表头 | 文字不丢，位置会摊平（合并关系不还原） |
| 无框表格 | 连"这里有表"都可能识别不出，转 Excel 时报"未识别到表格" |
| 倾斜 ≥1.5° 的扫描页 | 直接拒绝。实测 2° 会产出少一列的错表，宁可不做 |
| 拍照件手写内容 | 无法可靠识别 |
| 一页多表（扫描件） | 只取一张；文字版可逐表导出 |
| 续页无表头的续表 | Excel 不合并，只提示；猜错的代价比少并一次大 |
| 超长单元格 | 超过 Excel 的 32767 字符会被截断，程序会在提示里报数量 |

设计上还有一条容易误会的：**转 Excel 只导表格**，正文、标题、表说明、落款一律不进工作簿。
页内另有正文时，提示里会明说"其中 N 页除表格外还有正文，这些文字没有导出"。

## 技术选型

| 环节 | 组件 | 许可 |
|---|---|---|
| PDF 解析 | pdfplumber | MIT |
| 页面渲染 | pypdfium2 | BSD-3 / Apache-2.0 |
| PDF 写出 | pypdf | BSD-3 |
| OCR | rapidocr-onnxruntime | Apache-2.0 |
| Word 写出 | python-docx | MIT |
| Excel 写出 | openpyxl | MIT |
| 界面 | PySide6 | LGPL-3.0 |

**全链路禁用 AGPL**：不使用 PyMuPDF、pdf2docx、MinerU。PyMuPDF 是 AGPL-3.0 或商业双许可，
其 AGPL 传染性会让衍生产品也必须以 AGPL 开源。

PySide6 是 LGPL-3.0，不限制本项目自身的许可选择。分发时的义务见
[`docs/第三方许可与版权声明.txt`](docs/第三方许可与版权声明.txt)。

## 许可

[MIT](LICENSE)。第三方组件的版权与许可见 `docs/第三方许可与版权声明.txt`。
