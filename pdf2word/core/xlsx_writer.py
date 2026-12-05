# -*- coding: utf-8 -*-
"""
xlsx 写出层：把二维字符串表格落成 Excel 工作表。

与 docx_writer 的分工一致：这里只管"怎么写好看、写正确"，不管从 PDF 里怎么取表。

几个刻意的取舍：
  1. **数字识别很保守**。只有"纯整数/纯小数且无前导零"才转成数字类型。
     "01"、"00123"、"1,234"、"2026-12-05" 一律保持文本 —— 台账里的序号、
     行政区划代码、证件号一旦被 Excel 当成数字，前导零会当场消失，
     这种损失用户往往过很久才发现。宁可让用户手工转一次类型。
  2. **表头冻结 + 自动筛选**。公文台账动辄几十行，没有这两样翻页就开始骂人。
  3. **列宽按内容估算**，中文按两个字符宽算，上限 60 —— 太宽的列（整段备注）
     会被 Excel 拉成一条街，所以宁可截断显示，让用户自己调。
"""

from __future__ import annotations

import re
from typing import Iterable, List, Optional, Sequence, Set

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from ..infra.textsafe import clean_text

# 表头样式
HEADER_FONT = Font(bold=True, size=10)
HEADER_FILL = PatternFill("solid", fgColor="D9E2F3")
BODY_FONT = Font(size=10)

_THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)

LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

# 列宽估算
MIN_COL_WIDTH = 7
MAX_COL_WIDTH = 60
WRAP_THRESHOLD = 24  # 超过这个显示宽度的单元格自动换行

# Excel 工作表名的硬限制
MAX_SHEET_TITLE = 31
_BAD_TITLE_CHARS = re.compile(r"[\[\]:*?/\\]")

# Excel 单元格文本上限。openpyxl 超限会静默截断，不报错，
# 所以由调用方数出超限格子数并在提示里说明，别让用户以为内容完整。
MAX_CELL_CHARS = 32767

# 保守的数字识别
_INT_RE = re.compile(r"^-?(0|[1-9]\d{0,11})$")
_FLOAT_RE = re.compile(r"^-?(0|[1-9]\d{0,11})\.\d{1,6}$")


def coerce_value(value: Optional[str]):
    """
    把单元格字符串转成 Excel 值。

    空 -> None；纯整数/纯小数 -> int/float；其余（含前导零）-> 原字符串。
    """
    if value is None:
        return None
    # 先清控制字符：openpyxl 遇到 \x00/\x0b 之类会直接抛 IllegalCharacterError，
    # 一个不可见字符就能让整份 xlsx 写不出来。清洗放在最前面，后面才安全。
    text = str(clean_text(value)).replace("\r", " ").replace("\n", " ").strip()
    if not text:
        return None
    if _INT_RE.match(text):
        return int(text)
    if _FLOAT_RE.match(text):
        return float(text)
    return text


def display_width(text: str) -> int:
    """估算显示宽度：中日韩全角算 2，其余算 1。"""
    width = 0
    for ch in text:
        width += 2 if ord(ch) > 0x2E7F else 1
    return width


def sanitize_sheet_title(raw: str, used: Set[str]) -> str:
    """
    把任意文本变成合法且不重名的工作表名。

    Excel 的限制：不能含 [ ] : * ? / \\、不超过 31 字、不能为空、
    不区分大小写地不能重名。重名时追加 (2)(3)…，且追加后仍要满足长度限制。
    """
    title = _BAD_TITLE_CHARS.sub("-", (raw or "").strip())
    title = title.strip("'").strip()
    if not title:
        title = "表格"
    title = title[:MAX_SHEET_TITLE]

    if title.lower() not in used:
        return title

    index = 2
    while True:
        suffix = f"({index})"
        base = title[: MAX_SHEET_TITLE - len(suffix)]
        cand = base + suffix
        if cand.lower() not in used:
            return cand
        index += 1


def new_workbook() -> Workbook:
    """新建工作簿；openpyxl 默认带一个空 sheet，由调用方决定用不用。"""
    return Workbook()


def _normalize_rows(rows: Sequence[Sequence[Optional[str]]]) -> List[List[Optional[str]]]:
    """补齐列数（Excel 接受不等长行，但写入时要按最大列数对齐）。"""
    if not rows:
        return []
    n_cols = max((len(r) for r in rows), default=0)
    return [list(r) + [None] * (n_cols - len(r)) for r in rows]


def _put(ws: Worksheet, row: int, col: int, raw) -> "Cell":
    """
    写一格。

    这里多做一件事：**以 "=" 开头的文本强制按字符串存**。
    openpyxl 会把 "=xxx" 当成公式，PDF 表格里只要有这么一格，
    打开 Excel 就是 #NAME? 甚至真的被当成公式执行 —— 内容既显示错，
    又是个现成的公式注入口子。这类格子本该是文本，就让它老老实实当文本。
    """
    value = coerce_value(raw)
    cell = ws.cell(row=row, column=col, value=value)
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"
    return cell


def write_sheet(
    workbook: Workbook,
    title: str,
    rows: Sequence[Sequence[Optional[str]]],
    has_header: bool = True,
    used_titles: Optional[Set[str]] = None,
) -> Worksheet:
    """
    写一张工作表并返回它。

    has_header=True 时首行按表头处理（加粗、填充、冻结）。
    返回的 sheet 供调用方继续追加（例如合并续表）。
    """
    used = used_titles if used_titles is not None else set()
    name = sanitize_sheet_title(title, used)
    used.add(name.lower())

    ws = workbook.create_sheet(name)
    data = _normalize_rows(rows)
    if not data:
        return ws

    n_cols = len(data[0])

    for i, row in enumerate(data):
        for j, raw in enumerate(row):
            cell = _put(ws, i + 1, j + 1, raw)
            cell.font = HEADER_FONT if (has_header and i == 0) else BODY_FONT
            cell.border = BORDER
            if has_header and i == 0:
                cell.fill = HEADER_FILL
                cell.alignment = LEFT_WRAP
            else:
                cell.alignment = (
                    LEFT_WRAP if display_width(str(raw or "")) > WRAP_THRESHOLD else LEFT
                )

    # 列宽：按该列最长内容估算
    for j in range(n_cols):
        widest = 0
        for row in data:
            text = "" if j >= len(row) or row[j] is None else str(row[j])
            widest = max(widest, max((display_width(line) for line in text.split("\n")), default=0))
        ws.column_dimensions[get_column_letter(j + 1)].width = min(
            max(widest + 2, MIN_COL_WIDTH), MAX_COL_WIDTH
        )

    if has_header and len(data) > 1:
        ws.freeze_panes = "A2"
        # 自动筛选覆盖整张表：台账最常见的动作就是按某列筛
        ws.auto_filter.ref = f"A1:{get_column_letter(n_cols)}{len(data)}"
    elif has_header:
        ws.freeze_panes = "A2"

    return ws


def append_rows(
    ws: Worksheet,
    rows: Sequence[Sequence[Optional[str]]],
    style_as_body: bool = True,
) -> int:
    """
    在已有工作表末尾追加数据行（用于跨页续表的合并）。

    返回追加的行数。样式按正文处理，列宽不重算（首表时已按整表估过，
    续页通常更宽一点点，用户手动拉一下比每行重算更快）。
    """
    data = _normalize_rows(rows)
    if not data:
        return 0

    start = ws.max_row + 1
    for i, row in enumerate(data):
        for j, raw in enumerate(row):
            cell = _put(ws, start + i, j + 1, raw)
            if style_as_body:
                cell.font = BODY_FONT
                cell.border = BORDER
                cell.alignment = (
                    LEFT_WRAP if display_width(str(raw or "")) > WRAP_THRESHOLD else LEFT
                )
    return len(data)


def write_table_block(
    ws: Worksheet,
    start_row: int,
    rows: Sequence[Sequence[Optional[str]]],
    merges=None,
) -> int:
    """
    把一张表从 start_row 开始写进已有工作表，返回占用的行数。

    merges 是 (r1,c1,r2,c2) 相对表格自身的合并矩形，写出时整体下移。
    首行按表头样式（加粗、浅底、换行），其余按正文并加边框。
    """
    data = _normalize_rows(rows)
    if not data:
        return 0
    n_cols = len(data[0])
    for i, row in enumerate(data):
        for j, raw in enumerate(row):
            cell = _put(ws, start_row + i, j + 1, raw)
            cell.font = HEADER_FONT if i == 0 else BODY_FONT
            cell.border = BORDER
            if i == 0:
                cell.fill = HEADER_FILL
                cell.alignment = LEFT_WRAP
            else:
                cell.alignment = (
                    LEFT_WRAP if display_width(str(raw or "")) > WRAP_THRESHOLD else LEFT
                )
    for r1, c1, r2, c2 in merges or ():
        ws.merge_cells(
            start_row=start_row + r1,
            start_column=c1 + 1,
            end_row=start_row + r2,
            end_column=c2 + 1,
        )
    return len(data)


def write_document_sheet(
    workbook: Workbook,
    title: str,
    stream: Sequence[dict],
    used_titles: Optional[Set[str]] = None,
) -> Worksheet:
    """
    把整份文档的内容流写成**一张**工作表（照 WPS 的做法）：
    红头、标题、正文、落款逐行排，表格依次排在原文位置。

    stream 项：{"kind": "para", "para": {...}} / {"kind": "title", "text": ...}
    / {"kind": "table", "rows": [...], "merges": ...}。
    段落与标题只占 A 列（长文自动溢出到右边空列，Excel 的默认行为，不加框）；
    表格按自己的列数展开，前后各留一行空行分隔。
    """
    used = used_titles if used_titles is not None else set()
    name = sanitize_sheet_title(title, used)
    used.add(name.lower())
    ws = workbook.create_sheet(name)

    row = 1
    prev_kind = None
    for item in stream:
        kind = item.get("kind")
        if kind == "para":
            text = (item.get("para") or {}).get("text", "")
            cell = _put(ws, row, 1, text)
            cell.font = BODY_FONT
            cell.alignment = LEFT
            row += 1
            prev_kind = "para"
        elif kind == "title":
            cell = _put(ws, row, 1, item.get("text", ""))
            cell.font = Font(bold=True, size=11)
            cell.alignment = LEFT
            row += 1
            prev_kind = "title"
        elif kind == "table":
            # 表格数据可能直接放在项里，也可能挂在 block（TableBlock）上
            blk = item.get("block")
            rows = item.get("rows")
            if rows is None and blk is not None:
                rows = getattr(blk, "rows", [])
            merges = item.get("merges")
            if merges is None and blk is not None:
                merges = getattr(blk, "merges", None)
            if prev_kind is not None:
                row += 1  # 表前空一行，与正文隔开
            used_rows = write_table_block(ws, row, rows or [], merges)
            row += used_rows + 1  # 表后空一行
            prev_kind = "table"

    # 列宽：按整列最长内容估算（段落只占 A 列，长文溢出显示，不硬撑宽）
    n_cols = max(ws.max_column, 1)
    for j in range(n_cols):
        widest = 0
        for r in range(1, ws.max_row + 1):
            val = ws.cell(row=r, column=j + 1).value
            text = "" if val is None else str(val)
            widest = max(widest, max((display_width(line) for line in text.split("\n")), default=0))
        ws.column_dimensions[get_column_letter(j + 1)].width = min(
            max(widest + 2, MIN_COL_WIDTH), MAX_COL_WIDTH
        )
    return ws


def finalize(workbook: Workbook, remove_default: bool = True) -> Workbook:
    """删掉 openpyxl 自建的空白 sheet（只在没写任何表时保留，避免空工作簿）。"""
    if remove_default and len(workbook.worksheets) > 1:
        first = workbook.worksheets[0]
        if first.title == "Sheet" and first.max_row == 1 and first.max_column == 1:
            if first["A1"].value is None:
                workbook.remove(first)
    return workbook


def save(workbook: Workbook, path: str) -> None:
    """写盘。"""
    workbook.save(path)
