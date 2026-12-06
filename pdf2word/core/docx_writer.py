# -*- coding: utf-8 -*-
"""
docx 写出层：把段落与表格数据落成 python-docx 对象。

从原型 converter.py 拆出，行为保持一致。
"""

from __future__ import annotations

import io

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Emu, Pt, RGBColor

from ..infra.textsafe import clean_text

ALIGN_MAP = {
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "left": WD_ALIGN_PARAGRAPH.LEFT,
}

# 表格统一字号
TABLE_FONT_SIZE = 9

# 1pt = 12700 EMU（Word 内部单位）；PDF 的坐标单位也是 pt，所以换算就是乘这个数
EMU_PER_PT = 12700

# 西文字体统一 Times New Roman（与 WPS 转出来的公文一致；中文靠 eastAsia 属性）
LATIN_FONT = "Times New Roman"


def set_run_font(run, face: str) -> None:
    """
    给 run 设中文字体。

    python-docx 的 `run.font.name` 只写 w:ascii / w:hAnsi，**不写 w:eastAsia** ——
    中文字符走 eastAsia 属性，只设 ascii 的话 Word 里看到的还是默认宋体。
    实测（2026-12-06）：不设 eastAsia 时，标题设成黑体也不生效。
    """
    if not face:
        return
    run.font.name = face
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:eastAsia"), face)
    rfonts.set(qn("w:ascii"), LATIN_FONT)
    rfonts.set(qn("w:hAnsi"), LATIN_FONT)


def new_document() -> Document:
    """新建一个空白 docx。"""
    return Document()


def set_section_landscape(section, landscape: bool) -> None:
    """把一节的纸张方向设为横版/竖版。

    python-docx 只写 w:orient 属性、不会自动交换纸张宽高，这里手动换，
    保证"方向属性 = 宽高关系"始终一致。
    """
    w, h = section.page_width, section.page_height
    if landscape and w < h:
        section.page_width, section.page_height = h, w
    elif not landscape and w > h:
        section.page_width, section.page_height = h, w
    section.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT


class PageSections:
    """
    按源页横竖切换 Word 的节方向：横版页（含转正后是横版的扫描件）进横节，
    竖版页进竖节，方向不变就只分页不换节。

    为什么按页分节：横版附件表挤在竖版页面上会缩成一团（真实公文 20 列
    明细表在竖页上每个格子不足半厘米），照 WPS 的做法把这几页的 Word 页面
    横过来，正文仍保持竖版 —— 一份文档里横竖混排，各按各的方向。
    """

    def __init__(self, doc):
        self._doc = doc
        self._landscape = None

    def begin(self, landscape: bool) -> None:
        """在写一页内容之前调用。方向变了就插新节并设方向，没变只分页。"""
        if self._landscape is None:
            set_section_landscape(self._doc.sections[0], landscape)
        elif landscape == self._landscape:
            self._doc.add_page_break()
        else:
            sec = self._doc.add_section(WD_SECTION.NEW_PAGE)
            set_section_landscape(sec, landscape)
        self._landscape = landscape

    @property
    def current(self):
        """当前节方向：True 横版 / False 竖版 / None 还没写第一页。"""
        return self._landscape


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
    if para.get("font"):
        set_run_font(run, para["font"])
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


def content_width(doc, page_width: float):
    """
    当前节的正文宽度（pt）= 页宽 − 左右页边距，以及左右边距本身。

    插图按 bbox 等比换算；比正文宽就缩到正文宽，否则会顶出纸张右边缘
    （Word 不会自动缩，只会让图压在页边距上甚至被裁掉）。
    """
    sec = doc.sections[-1]
    left = sec.left_margin.pt if sec.left_margin is not None else 72.0
    right = sec.right_margin.pt if sec.right_margin is not None else 72.0
    return max(page_width - left - right, 20.0), left, right


def write_image(doc, item: dict, stats: dict, page_width: float) -> bool:
    """
    把一张图写进 Word：单独成段（inline 图占一行），按 bbox 1:1 换算。

    为什么不浮动定位：绝对定位把图的锚点钉在段落上，用户一改字、一删段，
    图就跑到别处；可编辑性比"贴得像原件"重要得多（开工手册 13.3 第 3 条）。
    """
    w_pt, h_pt = float(item["w"]), float(item["h"])
    if w_pt <= 0 or h_pt <= 0:
        _skip_image(stats, "too_small")
        return False

    avail, left_margin, right_margin = content_width(doc, page_width)
    scale = min(1.0, avail / w_pt)

    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(4)
    pf.space_after = Pt(4)

    # 居中还是靠左：看 bbox 左右留白是否对称 —— 正文宽度内居中插的图，
    # 左留白 ≈ 右留白；贴着左边距的（正文旁的小图标/流程图）留白差得远。
    left_gap = float(item["x0"]) - left_margin
    right_gap = (page_width - right_margin) - float(item["x1"])
    if abs(left_gap - right_gap) <= max(6.0, w_pt * 0.05):
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT

    run = p.add_run()
    try:
        run.add_picture(
            io.BytesIO(item["data"]),
            width=Emu(int(round(w_pt * scale * EMU_PER_PT))),
            height=Emu(int(round(h_pt * scale * EMU_PER_PT))),
        )
    except Exception:
        # 一张坏图不能废掉整份文件：把空段落一起撤掉，记账后继续
        p._element.getparent().remove(p._element)
        _skip_image(stats, "write_error")
        return False

    stats["images_added"] += 1
    return True


def _skip_image(stats: dict, reason: str) -> None:
    """记一次跳过（按原因分档，提示语要报给用户）。"""
    reasons = stats.setdefault("image_skip_reasons", {})
    reasons[reason] = reasons.get(reason, 0) + 1
