# -*- coding: utf-8 -*-
"""
造验收样本。

背景：需求 7.1 要求覆盖十类文档，但项目一直缺这六类样本，
相关验收标准全是"推定"的（见交接说明 10.5 / 15.8）。本脚本把能自己造的造出来，
造不了的（真实排版）从本机或网络取，全部登记到 samples/manifest.json。

用法：
    python scripts/make_samples.py            # 造常规样本（默认，几十秒）
    python scripts/make_samples.py --big      # 额外造 >200MB 的大文件（约 1 分钟、200MB 磁盘）
    python scripts/make_samples.py --only 双栏

产物：
    samples/generated/    自己造的（体积小，可入库）
    samples/big/          超大文件（不入库）
    samples/real/         下载或从本机取的真实文件（私人文件不入库）
    samples/manifest.json 清单：类别、来源、页数、期望结果、验收标准
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import sys

from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfgen import canvas

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GEN = os.path.join(ROOT, "samples", "generated")
BIG = os.path.join(ROOT, "samples", "big")
REAL = os.path.join(ROOT, "samples", "real")
MANIFEST = os.path.join(ROOT, "samples", "manifest.json")

PAGE_W, PAGE_H = A4
MARGIN = 72
COL_GAP = 24
BODY_SIZE = 10.5
LEADING = 15.0

FONT = "STSong-Light"
pdfmetrics.registerFont(UnicodeCIDFont(FONT))

ENCRYPT_PASSWORD = "sample123"

# 一段足够长的中文正文，用于自动折行。
# 故意只用一个句号（在段尾）：段落中间若出现"。"并且正好落在折行处，
# 合并规则会判定"上一段已结束"，测出来的段数偏多其实是样本本身的锅。
_BODY = (
    "本段用于验证双栏排版下的阅读顺序，判断依据是段首编号是否按阅读顺序递增，"
    "双栏文档的关键在于必须先读完左栏的全部内容再转到右栏，而不是左右交替地跳着读，"
    "错误实现会把左右两栏同一水平位置的行合并成一段，读起来语句支离破碎且无法校正，"
    "为了提高判别性，每一段都以编号开头并按阅读顺序递增。"
)


def _actual_pages(path: str) -> int:
    """实际页数一律回读 PDF，不拿生成参数糊弄（第一版就吃过这个亏）。"""
    from pypdf import PdfReader

    try:
        return len(PdfReader(path).pages)
    except Exception:
        return 0


def _wrap(text: str, width: float, size: float = BODY_SIZE) -> list:
    """按像素宽度折行（中文按字符切，够用）。"""
    lines, cur = [], ""
    for ch in text:
        if pdfmetrics.stringWidth(cur + ch, FONT, size) <= width:
            cur += ch
        else:
            lines.append(cur)
            cur = ch
    if cur:
        lines.append(cur)
    return lines


# ---------------------------------------------------------------- 双栏

def make_two_column(path: str, pages: int = 4) -> dict:
    """
    双栏合成样本：每段以 [P01] 这种编号开头，编号即真实阅读顺序。

    验收标准：转出的 Word 里编号必须单调递增（允许跨页），
    不能出现 1,7,2,8 这种左右栏交替。
    """
    c = canvas.Canvas(path, pagesize=A4)
    c.setTitle("双栏排版合成样本")
    col_w = (PAGE_W - 2 * MARGIN - COL_GAP) / 2
    cols_x = [MARGIN, MARGIN + col_w + COL_GAP]
    top, bottom = PAGE_H - MARGIN, MARGIN

    TITLE_H = 3 * LEADING          # 首页留出标题高度，否则标题会压到右栏
    seq = []                        # 真实阅读顺序
    state = {"page": 1, "col": 0, "y": top - TITLE_H, "opened": False}

    def open_page() -> None:
        if state["opened"]:
            c.showPage()
        state["page"] += 1 if state["opened"] else 0
        state["opened"] = True
        state["col"] = 0
        state["y"] = top - (TITLE_H if state["page"] == 1 else 0)

    # 首页标题（与正文同页，故状态直接按"已开页"处理）
    c.setFont(FONT, 15)
    c.drawCentredString(PAGE_W / 2, top - 6, "双栏排版合成样本（阅读顺序按编号）")
    state["opened"] = True

    n = 1
    while state["page"] <= pages:
        para = f"[P{n:02d}] " + _BODY
        lines = _wrap(para, col_w)
        need = len(lines) + 1  # 段后留一行

        if state["y"] - need * LEADING < bottom:
            if state["col"] == 0:
                state["col"] = 1
                state["y"] = top - (TITLE_H if state["page"] == 1 else 0)
            else:
                open_page()
                if state["page"] > pages:
                    break

        c.setFont(FONT, BODY_SIZE)
        for line in lines:
            c.drawString(cols_x[state["col"]], state["y"] - BODY_SIZE, line)
            state["y"] -= LEADING
        state["y"] -= LEADING
        seq.append(f"P{n:02d}")
        n += 1

    c.save()
    return {
        "id": "two_column",
        "file": os.path.relpath(path, ROOT),
        "category": "双栏排版",
        "origin": "generated",
        "pages": _actual_pages(path),
        "note": "每段以 [Pnn] 编号，编号顺序即真实阅读顺序",
        "expect": {
            "auto_check": "docx 中 [Pnn] 编号出现顺序须单调递增",
            "hard_fail": "出现左右栏交替（后一个编号小于前一个）",
        },
        "ground_truth": {"reading_order": seq},
    }


# ---------------------------------------------------------------- 图文混排

def _chart_png(path: str, width: int = 520, height: int = 300, seed: int = 1) -> str:
    """画一张柱状图当插图，避免引入外部图片素材。"""
    from PIL import Image, ImageDraw

    img = Image.new("RGB", (width, height), "white")
    d = ImageDraw.Draw(img)
    d.rectangle([10, 10, width - 10, height - 10], outline="black", width=2)
    d.line([50, height - 50, width - 30, height - 50], fill="black", width=2)
    d.line([50, 30, 50, height - 50], fill="black", width=2)
    for i in range(6):
        h = 40 + ((i * 37 + seed * 53) % 180)
        x = 70 + i * 70
        d.rectangle([x, height - 50 - h, x + 45, height - 50], fill="#4a7bb7", outline="black")
        d.text((x + 8, height - 42), f"{2019 + i}", fill="black")
    img.save(path)
    return path


def make_with_images(path: str, pages: int = 4) -> dict:
    """
    图文混排合成样本：正文 + 插图 + 图注。

    验收标准：图片不能被判成表格（伪表格）；正文段落不能被图片截断成两段。
    """
    from reportlab.lib.utils import ImageReader

    tmp_png = path + "_fig.png"
    _chart_png(tmp_png)
    reader = ImageReader(tmp_png)

    c = canvas.Canvas(path, pagesize=A4)
    c.setTitle("图文混排合成样本")
    x0 = MARGIN
    width = PAGE_W - 2 * MARGIN
    y = PAGE_H - MARGIN

    c.setFont(FONT, 16)
    c.drawCentredString(PAGE_W / 2, y - 6, "图文混排合成样本")
    y -= 2 * LEADING

    n = 1
    for page in range(pages):
        c.setFont(FONT, 12)
        c.drawString(x0, y - 4, f"{page + 1}. 第 {page + 1} 节 标题")
        y -= LEADING * 1.8

        for _ in range(2):
            lines = _wrap(f"[T{n:02d}] " + _BODY, width)
            c.setFont(FONT, BODY_SIZE)
            for line in lines:
                c.drawString(x0, y - BODY_SIZE, line)
                y -= LEADING
            y -= LEADING * 0.6
            n += 1

        img_h = 190
        c.drawImage(reader, x0 + 40, y - img_h, width=width - 80, height=img_h, preserveAspectRatio=True)
        y -= img_h + LEADING
        c.setFont(FONT, 9)
        c.drawCentredString(PAGE_W / 2, y, f"图 {page + 1}  合成柱状图（不是表格）")
        y -= LEADING * 2

        if page < pages - 1:
            c.showPage()
            y = PAGE_H - MARGIN

    c.save()
    os.remove(tmp_png)
    return {
        "id": "with_images",
        "file": os.path.relpath(path, ROOT),
        "category": "含图片文档",
        "origin": "generated",
        "pages": pages,
        "note": "每页正文两段 + 一张合成柱状图（520×300px / 190pt 高）+ 图注",
        "expect": {
            "auto_check": "tables 计数须为 0；每页 1 张、共 4 张 inline 图，宽高与 PDF bbox 差 ≤2%；[Tnn] 编号顺序递增",
            "hard_fail": "把插图识别成表格、段落被图片截断，或插图数量/尺寸不对",
        },
    }


# ---------------------------------------------------------------- 跨页表格

# 8 列总宽必须 <= 页面可用宽度（A4 595 - 左右各 72 = 451），
# 第一版总宽 592 超出页面，右侧两列被裁掉 —— 光看 docx 结构看不出来，要渲染才知道。
_COLS = [
    ("序号", 30), ("单位名称", 92), ("负责人", 54), ("职务", 62),
    ("联系电话", 74), ("办公地址", 84), ("备注一", 28), ("备注二", 27),
]

_ROWS = 45


def _cell_text(r: int, ci: int) -> str:
    texts = [
        f"{r:02d}", f"示例单位{r:02d}", f"负责人{r:02d}", "副科长",
        f"1390319{r:04d}", "太行大街1号",
        # 备注列不要整列为空：空列会被 drop_sparse_columns 按设计丢弃，
        # 那样测出来的"少一列"是预期行为，不是缺陷。
        ("已核" if r % 3 == 0 else ""),
        (f"{r * 7 % 100}件" if r % 2 == 0 else ""),
    ]
    return texts[ci]


def make_cross_page_table(path: str, repeat_header: bool = True) -> dict:
    """
    跨页表格合成样本：8 列 × 45 行，必然跨页。

    repeat_header=True 时每页都画表头（真实公文台账的常见做法），
    False 时续页直接接数据行 —— 这两种是"跨页表格合并关系未验证"的两种典型形态。

    验收标准：转出的 Word 里表格列数 = 8；数据行不得丢失；
    表头重复时不应被当成第二张独立的表而丢掉行。
    """
    c = canvas.Canvas(path, pagesize=A4)
    c.setTitle("跨页表格合成样本")

    x0 = MARGIN
    top = PAGE_H - MARGIN
    row_h = 22.0
    header_h = 26.0

    c.setFont(FONT, 14)
    c.drawCentredString(PAGE_W / 2, top - 4, "分包单位工作台账（跨页表格）")
    y = top - 30

    total_w = sum(w for _t, w in _COLS)

    def draw_header(y_top: float) -> float:
        c.setFont(FONT, 9)
        x = x0
        for title, w in _COLS:
            c.rect(x, y_top - header_h, w, header_h)
            c.drawCentredString(x + w / 2, y_top - header_h + 8, title)
            x += w
        return y_top - header_h

    def draw_row(y_top: float, r: int) -> float:
        c.setFont(FONT, 7)
        x = x0
        for ci, (title, w) in enumerate(_COLS):
            c.rect(x, y_top - row_h, w, row_h)
            c.drawString(x + 1.5, y_top - row_h + 6, _cell_text(r, ci))
            x += w
        return y_top - row_h

    page_rows = []
    r = 1
    first_page = True
    while r <= _ROWS:
        if repeat_header or first_page:
            y = draw_header(y)
        start = r
        while r <= _ROWS and y - row_h >= MARGIN + 20:
            y = draw_row(y, r)
            r += 1
        page_rows.append((start, r - 1))
        first_page = False
        if r <= _ROWS:
            c.showPage()
            y = PAGE_H - MARGIN
            c.setFont(FONT, 14)
            c.drawCentredString(PAGE_W / 2, y - 4, "分包单位工作台账（续）")
            y = y - 30

    c.save()
    return {
        "id": "cross_page_table_header" if repeat_header else "cross_page_table_plain",
        "file": os.path.relpath(path, ROOT),
        "category": "跨页表格",
        "origin": "generated",
        "pages": len(page_rows),
        "note": f"8 列 × {_ROWS} 行，每页 {'重复表头' if repeat_header else '仅首页有表头'}",
        "expect": {
            "auto_check": "表格总列数 = 8；数据行合计 = 45；行内容不丢不串",
            "hard_fail": "续页数据被当成新表丢掉、列数错乱、表头重复导致错行",
        },
        "ground_truth": {
            "columns": len(_COLS),
            "rows": _ROWS,
            "rows_per_page": [[a, b] for a, b in page_rows],
            "repeat_header": repeat_header,
        },
    }


# ---------------------------------------------------------------- 正文 + 表格混排

_MIXED_NOTICE = [
    "各部门、各下属单位：",
    "为进一步规范台账管理工作，提升数据质量，经研究决定，现就有关事项通知如下。",
    "各单位要充分认识台账管理的重要性，把台账建设作为基础性工作抓紧抓实，",
    "确保每一项数据都有据可查、有源可溯，坚决杜绝漏报、错报、迟报等问题的发生。",
    "一、明确责任分工。各单位主要负责人对本单位台账数据的真实性负总责。",
    "二、规范填报口径。各项指标必须严格按照统一口径填报，不得自行增减项目。",
    "三、强化审核把关。报送前须经本单位负责人审核签字，发现异常的应及时核实更正。",
    "请各单位于十二月二十日前完成报送。",
    "特此通知。",
]

_MIXED_TAIL = ["（本表数据经各单位负责人确认后报送。）", "综合科　2026 年 12 月 5 日"]

_MIXED_HEADER = ["序号", "单位名称", "负责人", "备注"]


def make_mixed_content(path: str) -> dict:
    """
    正文 + 表格同页混排的公文样本。

    验的是「转 Excel 只导表格」这条核心取舍：同一页上表格上方的通知正文、
    标题、表说明，以及表格下方的说明和落款，一律不得进工作簿。

    这是最容易出事的形态 —— 一旦取表算法把相邻文字吃进表格，用户拿到的
    就是一张"表格里掺着通知正文"的怪文件，列对不上、筛选也没意义。
    """
    c = canvas.Canvas(path, pagesize=A4)
    c.setTitle("正文表格混排合成样本")

    x0 = MARGIN
    c.setFont(FONT, 16)
    c.drawCentredString(PAGE_W / 2, PAGE_H - MARGIN, "关于做好 2026 年度台账统计工作的通知")

    c.setFont(FONT, BODY_SIZE)
    y = PAGE_H - MARGIN - 40
    for line in _MIXED_NOTICE:
        c.drawString(x0, y, line)
        y -= 18

    y -= 6
    c.setFont(FONT, 10)
    c.drawString(x0, y, "表 1　各单位台账报送情况")
    y -= 16

    col_w, row_h = 110.0, 24.0
    data = [_MIXED_HEADER] + [
        [f"{n:02d}", f"单位{n:02d}", "张三" if n % 2 else "李四", ""] for n in range(1, 6)
    ]
    total_w = col_w * len(_MIXED_HEADER)
    rows, cols = len(data), len(_MIXED_HEADER)
    bottom = y - row_h * rows
    for i in range(rows + 1):
        c.line(x0, y - i * row_h, x0 + total_w, y - i * row_h)
    for j in range(cols + 1):
        c.line(x0 + j * col_w, y, x0 + j * col_w, bottom)
    c.setFont(FONT, 9)
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            if val:
                c.drawString(x0 + j * col_w + 4, y - (i + 1) * row_h + 7, str(val))

    c.setFont(FONT, BODY_SIZE)
    y = bottom - 26
    for line in _MIXED_TAIL:
        c.drawString(x0, y, line)
        y -= 18

    c.showPage()
    c.save()

    return {
        "id": "mixed_text_table",
        "file": os.path.relpath(path, ROOT),
        "category": "正文表格混排",
        "origin": "generated",
        "pages": 1,
        "note": "1 页公文：通知正文 + 4 列 5 行表格 + 表下说明与落款，表格上下都有文字",
        "expect": {
            "auto_check": "转 Excel 只出 1 张表、6 行 4 列；正文、标题、表说明、落款一个字都不出现在工作簿里",
            "hard_fail": "工作簿里混入正文语句；或表格列数/行数不对（说明取表把相邻文字吃了进去）",
        },
        "ground_truth": {
            "tables": 1,
            "rows": 6,
            "data_rows": 5,
            "columns": 4,
            "header": _MIXED_HEADER,
            "prose_markers": ["各部门", "特此通知", "综合科", "台账报送情况", "关于做好", "确认后报送"],
        },
    }


# ---------------------------------------------------------------- 扫描件表格

def _image_only_pdf(src_pdf: str, out_path: str, dpi: int = 200,
                    rotate_deg: float = 0.0, pages: int = 1) -> str:
    """把文字版 PDF 渲染成图片再包成 PDF，模拟"打印后扫描"。"""
    import pypdfium2 as pdfium
    from reportlab.lib.utils import ImageReader

    doc = pdfium.PdfDocument(src_pdf)
    c = canvas.Canvas(out_path, pagesize=A4)
    tmp = out_path + "_p.jpg"
    for i in range(min(pages, len(doc))):
        pil = doc[i].render(scale=dpi / 72.0).to_pil().convert("RGB")
        if rotate_deg:
            pil = pil.rotate(rotate_deg, resample=2, expand=False, fillcolor="white")
        pil.save(tmp, quality=88)
        c.drawImage(ImageReader(tmp), 0, 0, width=A4[0], height=A4[1])
        c.showPage()
    c.save()
    doc.close()
    if os.path.exists(tmp):
        os.remove(tmp)
    return out_path


def make_borderless_table(path: str) -> str:
    """无框表格：只有按列对齐的文字，没有一条线（用于验证"不做/不假装"）。"""
    c = canvas.Canvas(path, pagesize=A4)
    c.setFont(FONT, 10)
    c.drawString(MARGIN, PAGE_H - MARGIN, "无框表格（按列对齐，无表格线）")
    cols = [MARGIN, 150, 250, 340, 430, 510]
    header = ["序号", "单位", "负责人", "电话", "备注"]
    y = PAGE_H - MARGIN - 30
    for j, h in enumerate(header):
        c.drawString(cols[j], y, h)
    y -= 20
    for i in range(1, 16):
        vals = [f"{i:02d}", f"单位{i:02d}", f"负责人{i:02d}", f"1390319{i:04d}", "已核" if i % 2 else ""]
        for j, v in enumerate(vals):
            c.drawString(cols[j], y, v)
        y -= 18
    c.save()
    return path


def make_scan_tables(cross_src: str) -> list:
    """三种扫描表格：标准带框、倾斜 2 度、无框。"""
    bordered = os.path.join(GEN, "扫描表格_带框.pdf")
    skewed = os.path.join(GEN, "扫描表格_倾斜2度.pdf")
    borderless_img = os.path.join(GEN, "扫描表格_无框.pdf")
    borderless_src = os.path.join(GEN, "_无框源.pdf")

    _image_only_pdf(cross_src, bordered, dpi=200)
    _image_only_pdf(cross_src, skewed, dpi=200, rotate_deg=2.0)
    make_borderless_table(borderless_src)
    _image_only_pdf(borderless_src, borderless_img, dpi=200)
    os.remove(borderless_src)

    return [
        {
            "id": "scan_table_bordered",
            "file": os.path.relpath(bordered, ROOT),
            "category": "扫描件表格",
            "origin": "generated",
            "pages": 1,
            "note": "把跨页台账第 1 页渲染成 200dpi 图片再包成 PDF（无字符、无矢量线）",
            "expect": {
                "auto_check": "应重建出 Word 表格：8 列、29 行（表头+28 行数据），首行含「序号」",
                "hard_fail": "退化成纯文字，或重建出列数不对的表",
            },
            "ground_truth": {"columns": 8, "rows": 29},
        },
        {
            "id": "scan_table_skewed",
            "file": os.path.relpath(skewed, ROOT),
            "category": "扫描件表格",
            "origin": "generated",
            "pages": 1,
            "note": "同上但整体旋转 2 度，模拟真实扫描歪斜（二期：自动转正后重建）",
            "expect": {
                "auto_check": "二期做倾角矫正：2° 歪页转正后应重建出 **8 列**的表，提示语说明已自动转正",
                "hard_fail": "重建出列数不对的表，或转正后仍然不重建、也不提示",
            },
            "ground_truth": {"columns": 8},
        },
        {
            "id": "scan_table_borderless",
            "file": os.path.relpath(borderless_img, ROOT),
            "category": "扫描件表格",
            "origin": "generated",
            "pages": 1,
            "note": "只有列对齐、没有表格线（二期才做）",
            "expect": {
                "auto_check": "不重建表格（无框），文字正常输出并提示「未能重建」",
                "hard_fail": "硬凑出一张错表",
            },
        },
    ]


def make_sideways_scan(path: str) -> dict:
    """
    横版表格扫描样本：横排的 8 列表格侧躺在竖版页上（内容整体转 90°）。

    对应真实公文"附件表打横印"的形态：纸是竖的、表是横的，要侧头看。
    验收：转正后重建出表格；Word 里这一页按**横版页面**输出（页面横放）。
    """
    import pypdfium2 as pdfium
    from reportlab.lib.utils import ImageReader

    src = os.path.join(GEN, "_横版表源.pdf")
    land_w, land_h = PAGE_H, PAGE_W  # 横版画布
    c = canvas.Canvas(src, pagesize=(land_w, land_h))
    c.setTitle("横版表格合成样本")

    # 横版页面宽，列宽放大 1.5 倍铺满
    cols = [(t, w * 1.5) for t, w in _COLS]
    total_w = sum(w for _t, w in cols)
    x0 = (land_w - total_w) / 2
    header_h, row_h = 26.0, 22.0

    c.setFont(FONT, 14)
    c.drawCentredString(land_w / 2, land_h - MARGIN, "附件1 横版表格合成样本（内容侧躺）")
    y = land_h - MARGIN - 30

    c.setFont(FONT, 9)
    x = x0
    for title, w in cols:
        c.rect(x, y - header_h, w, header_h)
        c.drawCentredString(x + w / 2, y - header_h + 8, title)
        x += w
    y -= header_h

    c.setFont(FONT, 7)
    for r in range(1, 13):  # 表头 1 行 + 数据 12 行
        x = x0
        for ci, (_t, w) in enumerate(cols):
            c.rect(x, y - row_h, w, row_h)
            c.drawString(x + 1.5, y - row_h + 6, _cell_text(r, ci))
            x += w
        y -= row_h
    c.save()

    # 渲染成图后整体转 90° 塞回竖版页 → 侧躺的扫描件（与真实附件表同形态）
    doc = pdfium.PdfDocument(src)
    pil = doc[0].render(scale=200 / 72.0).to_pil().convert("RGB")
    doc.close()
    pil = pil.rotate(-90, expand=True)
    tmp = path + "_p.jpg"
    pil.save(tmp, quality=88)
    c2 = canvas.Canvas(path, pagesize=A4)
    c2.drawImage(ImageReader(tmp), 0, 0, width=PAGE_W, height=PAGE_H)
    c2.showPage()
    c2.save()
    os.remove(tmp)
    os.remove(src)

    return {
        "id": "scan_table_sideways",
        "file": os.path.relpath(path, ROOT),
        "category": "扫描件表格",
        "origin": "generated",
        "pages": 1,
        "note": "横版 8 列表格侧躺在竖版页上（内容转 90°，200dpi 图片 PDF）",
        "expect": {
            "auto_check": "转正后重建出 8 列 × 13 行表格，且 Word 里这一页是横版页面（页面横放）",
            "hard_fail": "方向不转正、表格挤回竖版页面、或重建出列数不对的表",
        },
        "ground_truth": {
            "columns": 8,
            "rows": 13,
            "rotated_pages": 1,
            "landscape_pages": 1,
        },
    }


# ---------------------------------------------------------------- 加密

def make_encrypted(src: str, out_128: str, out_256: str) -> list:
    """把一份普通 PDF 分别加密成 AES-128 / AES-256，模拟现实的加密公文。"""
    from pypdf import PdfReader, PdfWriter

    infos = []
    for algo, out in (("AES-128", out_128), ("AES-256", out_256)):
        reader = PdfReader(src)
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
        writer.encrypt(user_password=ENCRYPT_PASSWORD, algorithm=algo)
        with open(out, "wb") as f:
            writer.write(f)
        infos.append(
            {
                "id": f"encrypted_{algo.replace('-', '').lower()}",
                "file": os.path.relpath(out, ROOT),
                "category": "加密文件",
                "origin": "generated",
                "pages": len(reader.pages),
                "password": ENCRYPT_PASSWORD,
                "note": f"{algo} 加密，密码 {ENCRYPT_PASSWORD}",
                "expect": {
                    "auto_check": "不给密码须报 encrypted；给错密码须报 wrong_password；给对密码须转换成功，输出不带密码",
                    "hard_fail": "把加密件误报成文件损坏，或解密后转换失败",
                },
            }
        )
    return infos


# ---------------------------------------------------------------- 损坏

def make_broken(src: str, trunc_path: str, xref_path: str) -> list:
    """截断 + 交叉引用表错乱，两种最常见的真实损坏形态。"""
    with open(src, "rb") as f:
        data = f.read()

    with open(trunc_path, "wb") as f:
        f.write(data[: int(len(data) * 0.6)])

    # 把 startxref 指向的偏移改成一个不可能的位置：目录项全部错位
    broken = data
    idx = broken.rfind(b"startxref")
    if idx >= 0:
        end = broken.find(b"%%EOF", idx)
        broken = broken[:idx] + b"startxref\n999999999\n" + broken[end:]
    with open(xref_path, "wb") as f:
        f.write(broken)

    return [
        {
            "id": "broken_truncated",
            "file": os.path.relpath(trunc_path, ROOT),
            "category": "损坏文件",
            "origin": "generated",
            "pages": None,
            "expected_error": "corrupted",
            "note": "原文件截去后 40%",
            "expect": {
                "auto_check": "报 corrupted 并跳过，不得崩溃",
                "hard_fail": "崩溃、卡死、或误报成别的错误类型",
            },
        },
        {
            "id": "broken_xref",
            "file": os.path.relpath(xref_path, ROOT),
            "category": "损坏文件",
            "origin": "generated",
            "pages": None,
            # 目录错乱有两种合理结局：pdfminer 重建后照常转，或明确报损坏跳过
            "expected_any": ["corrupted", "ok"],
            "note": "startxref 指向不存在的偏移（目录错乱）",
            "expect": {
                "auto_check": "报 corrupted 并跳过，或能被容错解析后正常转换；两者都接受，但不能崩溃",
                "hard_fail": "崩溃、卡死、或误报成加密/不是 PDF",
            },
        },
    ]


# ---------------------------------------------------------------- 超大

def make_many_pages(path: str, pages: int = 2001) -> dict:
    """超过 2000 页上限（体积只有 ~1MB），验证页数上限提示。"""
    c = canvas.Canvas(path, pagesize=A4)
    c.setFont(FONT, 10)
    for i in range(1, pages + 1):
        c.drawString(MARGIN, PAGE_H - MARGIN, f"第 {i} 页 / 共 {pages} 页（超大页数样本）")
        c.showPage()
    c.save()
    return {
        "id": "huge_pages",
        "file": os.path.relpath(path, ROOT),
        "category": "超大文件",
        "origin": "generated",
        "pages": pages,
        "expected_error": "too_many_pages",
        "note": f"{pages} 页，超过 2000 页上限",
        "expect": {
            "auto_check": "预检报 too_many_pages 并跳过（标红），不进入转换",
            "hard_fail": "强行转换或崩溃",
        },
    }


def make_huge_bytes(path: str, pages: int = 50) -> dict:
    """超过 200MB：每页一张噪声 JPEG，逐页不同以避免对象复用（50 页约 215MB）。"""
    from PIL import Image
    from reportlab.lib.utils import ImageReader

    c = canvas.Canvas(path, pagesize=A4)
    tmp = path + "_noise.jpg"
    for i in range(pages):
        img = Image.effect_noise((1900, 2600), 64).convert("RGB")
        img.save(tmp, quality=90)
        c.drawImage(ImageReader(tmp), MARGIN, MARGIN, width=PAGE_W - 2 * MARGIN, height=PAGE_H - 2 * MARGIN)
        c.showPage()
    c.save()
    if os.path.exists(tmp):
        os.remove(tmp)
    size_mb = os.path.getsize(path) / 1024 / 1024
    return {
        "id": "huge_bytes",
        "file": os.path.relpath(path, ROOT),
        "category": "超大文件",
        "origin": "generated",
        "pages": pages,
        "size_mb": round(size_mb, 1),
        "expected_error": "too_large",
        "note": f"{pages} 页噪声图片，约 {size_mb:.0f}MB，超过 200MB 上限",
        "expect": {
            "auto_check": "预检报 too_large 并跳过（标红），且校验发生在解析之前（要快）",
            "hard_fail": "先把 200MB 读一遍才报错，或崩溃",
        },
    }


# ---------------------------------------------------------------- 真实素材

LOCAL_CONFIG = os.path.join(ROOT, "local_samples.json")


def load_local_items() -> list:
    """
    从 local_samples.json 读本机真实样本的登记项。

    为什么不写死在代码里：这些路径带用户名、车牌号、政务文件名，属于个人信息，
    一旦进仓库就等于公开。所以路径放在一个不入库的本地文件里，
    开源版没有这个文件就只造合成样本，验收里 real_* 那几条自动消失。

    文件结构见 local_samples.example.json，格式：
        {"samples": [{"id": "...", "path": "D:/...", "category": "...", "pages": 5, "note": "..."}]}
    """
    if not os.path.exists(LOCAL_CONFIG):
        return []
    try:
        with open(LOCAL_CONFIG, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError) as exc:
        print(f"[警告] local_samples.json 读取失败，跳过真实样本：{exc}")
        return []
    items = data.get("samples") or []
    return [x for x in items if isinstance(x, dict) and x.get("path")]


def collect_real() -> list:
    """
    真实素材只登记路径、不复制（涉及个人文件）。
    下载来的公共论文放 samples/real/ 并入库。
    """
    infos = []

    acl = os.path.join(REAL, "acl_2col.pdf")
    if not os.path.exists(acl):
        src = os.path.join(ROOT, "samples", "_dl", "acl.pdf")
        if os.path.exists(src):
            shutil.copyfile(src, acl)
    if os.path.exists(acl):
        infos.append(
            {
                "id": "real_two_column",
                "file": os.path.relpath(acl, ROOT),
                "category": "双栏排版",
                "origin": "downloaded",
                "pages": 6,
                "note": "ACL 2020 论文（aclanthology.org/2020.acl-main.1.pdf），真实双栏排版",
                "license_note": "公开学术论文，仅作本地测试样本",
                "expect": {
                    "auto_check": "人工核对转出 docx 的段落顺序：左栏读完再右栏，句间不断裂",
                    "hard_fail": "同一水平位置左右栏被合并成一段（语序支离破碎）",
                },
            }
        )

    local = load_local_items()
    for item in local:
        if os.path.exists(item["path"]):
            infos.append(
                {
                    "id": item["id"],
                    "file": item["path"],
                    "category": item["category"],
                    "origin": "local",
                    "pages": item["pages"],
                    "note": item["note"] + "（本机文件，未复制入库）",
                    "expect": {
                        "auto_check": "人工核对；自动只记录段落/表格统计",
                        "hard_fail": "表格结构完全错乱或大量丢字",
                    },
                }
            )
    return infos


# ---------------------------------------------------------------- 主流程

def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="生成验收样本")
    ap.add_argument("--big", action="store_true", help="同时生成 >200MB 样本（约 1 分钟）")
    ap.add_argument("--only", default="", help="只造指定类别（子串匹配 id 或 category）")
    args = ap.parse_args(argv)

    for d in (GEN, BIG, REAL):
        os.makedirs(d, exist_ok=True)

    infos = []

    two_col = os.path.join(GEN, "双栏_合成.pdf")
    with_images = os.path.join(GEN, "图文混排_合成.pdf")
    cross_h = os.path.join(GEN, "跨页表格_表头重复.pdf")
    cross_p = os.path.join(GEN, "跨页表格_无表头续接.pdf")
    mixed = os.path.join(GEN, "混排_正文加表格.pdf")
    big_pages = os.path.join(GEN, "超大_2001页.pdf")
    trunc = os.path.join(GEN, "损坏_截断.pdf")
    xref = os.path.join(GEN, "损坏_xref错乱.pdf")

    infos.append(make_two_column(two_col))
    infos.append(make_with_images(with_images))
    infos.append(make_cross_page_table(cross_h, repeat_header=True))
    infos.append(make_cross_page_table(cross_p, repeat_header=False))
    infos.append(make_mixed_content(mixed))
    infos.append(make_many_pages(big_pages))
    infos += make_encrypted(
        two_col,
        os.path.join(GEN, "加密_AES128.pdf"),
        os.path.join(GEN, "加密_AES256.pdf"),
    )
    infos += make_broken(two_col, trunc, xref)
    infos += make_scan_tables(cross_h)
    infos.append(make_sideways_scan(os.path.join(GEN, "扫描表格_横版转正.pdf")))

    if args.big:
        infos.append(make_huge_bytes(os.path.join(BIG, "超大_201MB.pdf")))

    infos += collect_real()

    if args.only:
        infos = [i for i in infos if args.only in i["id"] or args.only in i["category"]]

    with open(MANIFEST, "w", encoding="utf-8") as f:
        json.dump({"samples": infos}, f, ensure_ascii=False, indent=2)

    print(f"共 {len(infos)} 个样本，清单写入 {MANIFEST}")
    for info in infos:
        size = ""
        path = info["file"]
        if os.path.exists(path):
            size = f"{os.path.getsize(path) / 1024 / 1024:.2f}MB"
        print(f"  {info['category']:<6} {info['id']:<26} {size:>8}  {info['note'][:40]}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
