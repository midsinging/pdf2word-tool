# -*- coding: utf-8 -*-
"""
docx 写出层：把段落与表格数据落成 python-docx 对象。

从原型 converter.py 拆出，行为保持一致。
"""

from __future__ import annotations

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

from ..infra.textsafe import clean_text

ALIGN_MAP = {
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "left": WD_ALIGN_PARAGRAPH.LEFT,
}

# 表格统一字号
TABLE_FONT_SIZE = 9


def new_document() -> Document:
    """新建一个空白 docx。"""
    return Document()


def write_paragraph(doc, para: dict, stats: dict, page_width: float) -> None:
    """把合并后的段落写入 docx。"""
    p = doc.add_paragraph()
    p.alignment = ALIGN_MAP.get(para.get("align") or "left", WD_ALIGN_PARAGRAPH.LEFT)
    pf = p.paragraph_format
    pf.space_after = Pt(4)

    # 控制字符必须在这里清掉：python-docx 写 XML 时遇到 \x00/\x0b/\x0c
    # 会抛 "All strings must be XML compatible"，一个字符就让整份转换失败。
    run = p.add_run(clean_text(para["text"]) or "")
    run.font.size = Pt(round(para["size"], 1))
    if para.get("bold"):
        run.font.bold = True
    if para.get("color") is not None:
        run.font.color.rgb = para["color"]

    # 首行缩进：左边界明显内缩，且不是居中/右对齐
    if para.get("align") == "left" and para["x0"] > page_width * 0.08 and len(para["text"]) > 20:
        pf.first_line_indent = Pt(21)

    stats["paragraphs"] += 1
    stats["chars"] += len(para["text"])
    stats["merged_lines"] += para.get("line_count", 1)


def write_table(doc, data, stats: dict, merges=None) -> None:
    """把二维数据写成 docx 表格，首行加粗。merges 是 (r1,c1,r2,c2) 合并矩形。"""
    if not data:
        return
    n_rows = len(data)
    n_cols = max(len(r) for r in data)
    if n_rows == 0 or n_cols == 0:
        return

    wt = doc.add_table(rows=n_rows, cols=n_cols)
    wt.style = "Table Grid"
    wt.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(data):
        for j in range(n_cols):
            val = row[j] if j < len(row) else None
            cell = wt.cell(i, j)
            cell.text = ""
            p = cell.paragraphs[0]
            txt = (clean_text(val) or "").replace("\n", " ").strip()
            if txt:
                run = p.add_run(txt)
                run.font.size = Pt(TABLE_FONT_SIZE)
                if i == 0:
                    run.font.bold = True

    # 合并单元格：文字已经归到左上格，这里把区域真正并起来。
    # 必须放在填字之后 —— python-docx 的 merge 会把被并格的文字拼进主格。
    for r1, c1, r2, c2 in merges or ():
        if (r1, c1) != (r2, c2):
            wt.cell(r1, c1).merge(wt.cell(r2, c2))

    stats["tables"] += 1
    stats["table_cells"] += n_rows * n_cols


def write_table_title(doc, title: str, stats: dict) -> None:
    """写出从表格里剥离出来的标题行。"""
    p = doc.add_paragraph()
    run = p.add_run(clean_text(title) or "")
    run.font.size = Pt(12)
    run.font.bold = True
    stats["table_titles_recovered"] += 1
