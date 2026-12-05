# -*- coding: utf-8 -*-
"""
页码区间规范。

三种拆分方式最终都归一成同一份"页码区间清单"，写出逻辑只需要认区间：

    页码范围 "1-3,5,8-10"  ->  [(1,3), (5,5), (8,10)]
    固定每 N 页             ->  [(1,N), (N+1,2N), ...]
    按份数均分 K 份         ->  每份页数均分，余数补给前面的份

约定：
  - 页码一律 **1 起、闭区间**，与用户看到的页码一致；
  - 上限不报错，只把末端裁到总页数并计入 `clamped` —— 用户写 "1-999" 是常事，
    为此拦下来只会让人莫名其妙；
  - 起始页超过总页数则明确报错，而不是产出一个空文件；
  - 顺序按用户书写顺序保留，不做合并排序 —— 用户可能就想按自己给的顺序出文件。
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import List, Optional, Tuple

from ..infra.errors import PageSpecError

# 分隔符：半角/全角逗号、顿号、分号、空白、换行
_SEP = re.compile(r"[,，、;；\s]+")

# 区间写法：1-3 / 1~3 / 1—3 / 1至3 / 1到3 / 1－3
_DASHES = r"[-~—–－至到]"
_RE_SPAN = re.compile(rf"^(\d+)\s*{_DASHES}\s*(\d+)$")
_RE_OPEN_END = re.compile(rf"^(\d+)\s*{_DASHES}$")      # "7-"   -> 7 到末页
_RE_OPEN_START = re.compile(rf"^{_DASHES}\s*(\d+)$")     # "-5"   -> 1 到 5
_RE_SINGLE = re.compile(r"^(\d+)$")
_ALL_WORDS = ("全部", "所有", "all", "ALL", "All")

MODE_RANGES = "ranges"
MODE_EVERY = "every"
MODE_PARTS = "parts"
MODES = (MODE_RANGES, MODE_EVERY, MODE_PARTS)


@dataclass(frozen=True)
class PageRange:
    """一个待拆出的连续页区间，start / end 均为 1 起闭区间。"""

    start: int
    end: int

    def __post_init__(self) -> None:
        if self.start < 1:
            raise PageSpecError("页码从 1 开始，不能小于 1。", detail=f"start={self.start}")
        if self.end < self.start:
            raise PageSpecError(
                f"起始页 {self.start} 大于结束页 {self.end}。",
                detail=f"{self.start}-{self.end}",
            )

    @property
    def count(self) -> int:
        return self.end - self.start + 1

    def zero_based(self) -> Tuple[int, int]:
        """给 pypdf/pdfplumber 用的 0 起左闭右开区间。"""
        return self.start - 1, self.end

    def label(self, total: int) -> str:
        """文件名里的页码标记。补零宽度随总页数走，保证按名字排序不乱。"""
        width = max(2, len(str(max(total, 1))))
        if self.start == self.end:
            return f"第{self.start:0{width}d}页"
        return f"第{self.start:0{width}d}-{self.end:0{width}d}页"

    def as_text(self) -> str:
        return str(self.start) if self.start == self.end else f"{self.start}-{self.end}"


@dataclass
class SplitPlan:
    """一次拆分的完整计划。"""

    total: int
    mode: str
    parts: List[PageRange] = field(default_factory=list)
    clamped: int = 0  # 被裁到总页数的区间个数

    @property
    def count(self) -> int:
        return len(self.parts)

    def ranges_text(self) -> str:
        return ",".join(p.as_text() for p in self.parts)

    def describe(self) -> str:
        """一句话说明，用于界面与命令行回显。"""
        head = {
            MODE_RANGES: "按页码范围",
            MODE_EVERY: "按固定页数",
            MODE_PARTS: "按份数均分",
        }.get(self.mode, self.mode)
        text = f"{head}拆成 {self.count} 份（共 {self.total} 页）"
        if self.clamped:
            text += f"，其中 {self.clamped} 个范围超出总页数已截断"
        return text


def _fail(token: str) -> PageSpecError:
    return PageSpecError(
        f"页码范围「{token}」看不懂。可写 1-3、5、8-10、7-（到末页）、-5（从首页起），多个用逗号分隔。",
        detail=f"bad token: {token!r}",
    )


def parse_range_text(text: str, total: int) -> Tuple[List[PageRange], int]:
    """
    解析"1-3,5,8-10"这类书写，返回 (区间清单, 被截断的区间个数)。

    任何非法写法抛 PageSpecError，message 直接可给用户看。
    """
    if total < 1:
        raise PageSpecError("这个文件没有可拆分的页面。", detail=f"total={total}")
    raw = (text or "").strip()
    if not raw:
        raise PageSpecError("还没有填写页码范围，例如 1-3,5,8-10。")

    tokens = [t for t in _SEP.split(raw) if t]
    if not tokens:
        raise PageSpecError("还没有填写页码范围，例如 1-3,5,8-10。")

    ranges: List[PageRange] = []
    clamped = 0

    for token in tokens:
        if token in _ALL_WORDS:
            ranges.append(PageRange(1, total))
            continue

        span = _RE_SPAN.match(token)
        if span:
            start, end = int(span.group(1)), int(span.group(2))
        else:
            open_end = _RE_OPEN_END.match(token)
            open_start = _RE_OPEN_START.match(token)
            single = _RE_SINGLE.match(token)
            if open_end:
                start, end = int(open_end.group(1)), total
            elif open_start:
                start, end = 1, int(open_start.group(1))
            elif single:
                start = end = int(single.group(1))
            else:
                raise _fail(token)

        if start < 1 or end < 1:
            raise PageSpecError(f"页码从 1 开始，「{token}」不是有效页码。", detail=f"token={token}")
        if start > total:
            raise PageSpecError(
                f"「{token}」的起始页 {start} 超过总页数 {total}。",
                detail=f"start={start}, total={total}",
            )
        if end < start:
            raise PageSpecError(
                f"「{token}」起始页 {start} 大于结束页 {end}。",
                detail=f"token={token}",
            )
        if end > total:
            end = total
            clamped += 1

        ranges.append(PageRange(start, end))

    return ranges, clamped


def ranges_by_every(total: int, every: int) -> List[PageRange]:
    """固定每 N 页一份，末份按实际页数。"""
    if total < 1:
        raise PageSpecError("这个文件没有可拆分的页面。", detail=f"total={total}")
    if every < 1:
        raise PageSpecError("每份页数必须大于 0。", detail=f"every={every}")
    out: List[PageRange] = []
    start = 1
    while start <= total:
        out.append(PageRange(start, min(start + every - 1, total)))
        start += every
    return out


def ranges_by_parts(total: int, parts: int) -> List[PageRange]:
    """按份数均分，除不尽的余数补给靠前的份（前面的份每份多一页）。"""
    if total < 1:
        raise PageSpecError("这个文件没有可拆分的页面。", detail=f"total={total}")
    if parts < 1:
        raise PageSpecError("份数必须大于 0。", detail=f"parts={parts}")
    if parts > total:
        raise PageSpecError(
            f"只拆 {parts} 份，但文件只有 {total} 页：每份至少要 1 页。",
            detail=f"parts={parts}, total={total}",
        )
    base, extra = divmod(total, parts)
    out: List[PageRange] = []
    start = 1
    for i in range(parts):
        size = base + (1 if i < extra else 0)
        out.append(PageRange(start, start + size - 1))
        start += size
    return out


def build_plan(
    total: int,
    mode: str = MODE_RANGES,
    spec: str = "",
    every: Optional[int] = None,
    parts: Optional[int] = None,
) -> SplitPlan:
    """按模式生成计划。三种模式最终都只是一串区间，写出逻辑不必关心模式。"""
    if mode == MODE_RANGES:
        ranges, clamped = parse_range_text(spec, total)
        return SplitPlan(total=total, mode=mode, parts=ranges, clamped=clamped)
    if mode == MODE_EVERY:
        return SplitPlan(total=total, mode=mode, parts=ranges_by_every(total, int(every or 0)))
    if mode == MODE_PARTS:
        return SplitPlan(total=total, mode=mode, parts=ranges_by_parts(total, int(parts or 0)))
    raise PageSpecError(f"未知的拆分方式：{mode}", detail=f"mode={mode!r}")


def plan_from_ranges(total: int, ranges: List[PageRange]) -> SplitPlan:
    """给程序化调用（测试、脚本）留的直通道。"""
    return SplitPlan(total=total, mode=MODE_RANGES, parts=list(ranges))
