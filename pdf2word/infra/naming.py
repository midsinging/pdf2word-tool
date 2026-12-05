# -*- coding: utf-8 -*-
"""
输出路径与命名规则。

硬规则：**绝不覆盖已有文件**。同名时自动加序号：
    报告.docx  ->  报告(1).docx  ->  报告(2).docx  ...

实现上做两层保护：
  1. reserve_output_path() 在转换开始前就占位（内存集合 + 磁盘检查），
     同一批里两个不同目录的同名 PDF 不会撞到同一个输出文件；
  2. resolve_before_save() 在真正写盘前再查一次磁盘，
     防止占位之后、写入之前被别的程序抢占了同名文件。
"""

from __future__ import annotations

import os
from typing import Iterable, Optional, Set

# 同一批次内已占用的输出路径
_reserved: Set[str] = set()


def reset_reservations() -> None:
    """清空占位记录。每批任务开始前调用。"""
    _reserved.clear()


def _taken(path: str) -> bool:
    return path in _reserved or os.path.exists(path)


def _candidate(directory: str, stem: str, index: Optional[int], ext: str) -> str:
    name = stem if index is None else f"{stem}({index})"
    return os.path.join(directory, name + ext)


def _first_free(directory: str, stem: str, ext: str, start: int = 1) -> str:
    if not _taken(_candidate(directory, stem, None, ext)):
        return _candidate(directory, stem, None, ext)
    index = start
    while True:
        cand = _candidate(directory, stem, index, ext)
        if not _taken(cand):
            return cand
        index += 1


def reserve_output_path(
    src_path: str,
    out_dir: Optional[str] = None,
    ext: str = ".docx",
) -> str:
    """
    为源 PDF 挑一个不冲突的输出路径并占位。

    out_dir 为 None 时输出到源文件所在目录；目录不存在会自动创建。
    返回绝对路径。
    """
    src_abs = os.path.abspath(src_path)
    directory = os.path.abspath(out_dir) if out_dir else os.path.dirname(src_abs)
    os.makedirs(directory, exist_ok=True)

    stem = os.path.splitext(os.path.basename(src_abs))[0]
    path = _first_free(directory, stem, ext)
    _reserved.add(path)
    return path


def reserve_path(directory: str, stem: str, ext: str = ".pdf") -> str:
    """
    按给定的文件名主干占位一个不冲突的路径（拆分功能的每个分段各占一个）。

    与 reserve_output_path 共用同一份占位集合，所以同一批里
    "A.pdf 拆出的 第01-03页" 和 "A_第01-03页.pdf 再拆" 不会撞名。
    """
    directory = os.path.abspath(directory)
    os.makedirs(directory, exist_ok=True)
    path = _first_free(directory, stem, ext)
    _reserved.add(path)
    return path


def resolve_before_save(path: str) -> str:
    """
    写盘前最后一道检查。

    如果占位的路径此刻已被别的文件占用，重新挑一个不冲突的路径并更新占位。
    正常情况下直接原样返回 path。
    """
    directory = os.path.dirname(path)
    stem, ext = os.path.splitext(os.path.basename(path))

    # 去掉可能已带的序号后缀，避免 报告(1) 变成 报告(1)(1)
    base = stem
    if base.endswith(")") and "(" in base:
        head, _, tail = base.rpartition("(")
        if tail[:-1].isdigit() and head:
            base = head

    if not os.path.exists(path):
        return path

    new_path = _first_free(directory, base, ext, start=1)
    _reserved.discard(path)
    _reserved.add(new_path)
    return new_path


def release(path: str) -> None:
    """转换失败时释放占位，避免后续文件无谓跳号。"""
    _reserved.discard(path)


def reserved_paths() -> Iterable[str]:
    """当前批次已占位的路径（只读视图，供测试与界面使用）。"""
    return tuple(sorted(_reserved))
