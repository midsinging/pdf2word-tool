# -*- coding: utf-8 -*-
"""
文本安全清洗：去掉 XML / xlsx 都不接受的控制字符。

背景（2026-12-05 自检实测）：
  PDF 提取出的文本可能带 C0 控制字符，例如 \x00、\x0b（Word 的软换行）、
  \x0c（分页）。它们在 XML 1.0 里是非法字符，两条产品线会因此**整份失败**：

    python-docx  -> ValueError: All strings must be XML compatible
    openpyxl     -> IllegalCharacterError: ... cannot be used in worksheets.

  而错误信息到用户那里会变成"文件可能已损坏"或"未预期的错误：
  IllegalCharacterError"，既看不出原因，也没有任何补救办法。
  一个不可见字符废掉整份文档，代价与收益完全不成比例，所以统一清掉。

  注意：str.strip() 只清**首尾**空白，\x0b / \x0c 也算空白。
  自检时把 \x0b 放在字符串开头测，strip 顺手清掉了，于是"看起来没事"——
  实际只在中间位置才暴露。所以清洗必须按字符集做，不能靠 strip。
"""

from __future__ import annotations

import re
from typing import Optional

# XML 1.0 的合法字符是 \x09 \x0a \x0d，以及 \x20-\uD7FF、\uE000-\uFFFD、
# \u10000-\u10FFFF。这里只清确定为非法的那批：
#   \x00-\x08  NUL..BS
#   \x0b       VT（Word 软换行）
#   \x0c       FF（分页）
#   \x0e-\x1f  SO..US
#   \x7f       DEL（合法但显示为异常方块，PDF 里出现基本都是垃圾）
_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")

# 换成空格而不是删除：\x0b/\x0c 原本起分隔作用，删掉会把前后两个词粘成一个。
_REPLACEMENT = " "


def clean_text(value: Optional[str]) -> Optional[str]:
    """把文本里的非法控制字符换成空格；None 原样返回。"""
    if value is None:
        return None
    text = str(value)
    if not _ILLEGAL.search(text):
        return text  # 绝大多数情况走这条，不做多余复制
    return _ILLEGAL.sub(_REPLACEMENT, text)


def has_illegal(value: Optional[str]) -> bool:
    """是否含非法控制字符（供统计与测试判断）。"""
    return bool(value) and bool(_ILLEGAL.search(str(value)))
