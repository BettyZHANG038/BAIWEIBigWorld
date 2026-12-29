#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""多当事人批量输出时的文件名备注规则（见 AGENTS.md 第 1 节第 5 条）。

一次任务涉及多个当事人时，在输出文件名扩展名前加当事人备注：
    01-案情分析与服务方案-杨女士.docx
单当事人时保持原文件名不变。
"""
from __future__ import annotations

import re
from pathlib import Path


def clean_label(label: str | None) -> str:
    """清理备注，避免路径注入或异常字符；空值表示不备注。"""
    if not label:
        return ""
    s = str(label).strip()
    s = re.sub(r"[\\/:*?\"<>|\s]+", "", s)
    s = s.strip("-_.")
    return s[:20]


def labeled_name(name: str, label: str | None) -> str:
    """在文件名的扩展名前插入“-备注”。"""
    clean = clean_label(label)
    if not clean:
        return name
    p = Path(name)
    return f"{p.stem}-{clean}{p.suffix}"


def find_output(out_dir: Path, name: str, label: str | None = None) -> Path | None:
    """定位输出文件：优先精确匹配带备注的文件，其次原文件名，最后唯一带备注匹配。"""
    clean = clean_label(label)
    if clean:
        p = out_dir / labeled_name(name, clean)
        if p.is_file():
            return p
    plain = out_dir / name
    if plain.is_file():
        return plain
    p = Path(name)
    candidates = sorted(out_dir.glob(f"{p.stem}-*{p.suffix}"))
    return candidates[0] if len(candidates) == 1 else None
