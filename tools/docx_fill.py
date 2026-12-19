#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""DOCX 占位符填充（python-docx）。

约定：
  - 占位符写作 {{字段名}}，可出现在正文、表格、页眉页脚。
  - 字段值为字符串时直接替换；如果整段只有一个占位符且值含换行，
    则按行展开成多个段落，沿用模板段落格式。
  - 展开支持三种轻量标记（只用于整段占位符）：
        ## 一级标题       -> 黑体、段前 12pt、与下段同页
        ### 二级标题      -> 仿宋加粗、段前 6pt、与下段同页
        > 法条引文        -> 楷体、左右缩进
        **整段加粗**      -> 仿宋加粗
  - 其余行为普通段落。

用法（被 skill 的 scripts 调用，也可单独测试）：
    from docx_fill import fill_document
    fill_document(template_docx, out_docx, data_dict)
"""

from __future__ import annotations

import copy
import re
import sys
from pathlib import Path

VENDOR = Path(__file__).resolve().parent / "_vendor"
if VENDOR.is_dir() and str(VENDOR) not in sys.path:
    sys.path.insert(0, str(VENDOR))

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

PLACEHOLDER_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")


class MissingFieldError(KeyError):
    pass


class UnresolvedPlaceholderError(RuntimeError):
    pass


def iter_paragraphs(doc):
    """遍历文档正文、表格（含嵌套）、页眉页脚中的所有段落（去重）。"""
    # 注意：lxml 会复用代理对象的 id，不能用 id(p._p) 去重；直接持有元素对象。
    seen: set = set()

    def walk(parent):
        for p in parent.paragraphs:
            if p._p not in seen:
                seen.add(p._p)
                yield p
        for table in parent.tables:
            for row in table.rows:
                for cell in row.cells:
                    if cell._tc in seen:
                        continue
                    seen.add(cell._tc)
                    yield from walk(cell)

    yield from walk(doc)

    for section in doc.sections:
        for part in (
            section.header,
            section.footer,
            section.first_page_header,
            section.first_page_footer,
            section.even_page_header,
            section.even_page_footer,
        ):
            if part is None:
                continue
            try:
                yield from walk(part)
            except Exception:  # noqa: BLE001 - 某些模板无页眉页脚部件
                continue


def _clear_content(p: Paragraph) -> None:
    """删除段落里除 pPr 外的内容（runs、书签等），保留段落格式。"""
    for child in list(p._p):
        if child.tag != qn("w:pPr"):
            p._p.remove(child)


def _set_run_font(run, name: str, size: float, bold: bool) -> None:
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bool(bold)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), name)


def _base_run_style(p: Paragraph) -> tuple[str, float, bool]:
    if not p.runs:
        return "仿宋", 12.0, False
    run = p.runs[0]
    name = run.font.name or "仿宋"
    size = run.font.size.pt if run.font.size else 12.0
    return name, float(size), bool(run.bold)


def _normalize_lines(value) -> list[str]:
    if isinstance(value, (list, tuple)):
        value = "\n".join(str(v) for v in value)
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()
    return lines or [""]


def _classify(line: str) -> tuple[str, str, bool]:
    """返回 (kind, text, bold)。"""
    raw = line.strip()
    if raw.startswith("## "):
        return "h1", raw[3:].strip(), False
    if raw.startswith("### "):
        return "h2", raw[4:].strip(), True
    if raw.startswith("> "):
        return "quote", raw[2:].strip(), False
    if len(raw) > 4 and raw.startswith("**") and raw.endswith("**"):
        return "body", raw[2:-2].strip(), True
    return "body", line.rstrip(), False


def _format_paragraph(p: Paragraph, kind: str, base_font: str, base_size: float,
                      base_bold: bool, text: str, bold: bool) -> None:
    if kind == "h1":
        font, size, is_bold = "黑体", base_size, False
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p.paragraph_format.line_spacing = Pt(26)
        p.paragraph_format.first_line_indent = Pt(28)
        p.paragraph_format.keep_with_next = True
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif kind == "h2":
        font, size, is_bold = "仿宋", base_size, True
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p.paragraph_format.line_spacing = Pt(26)
        p.paragraph_format.first_line_indent = Pt(28)
        p.paragraph_format.keep_with_next = True
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif kind == "quote":
        font, size, is_bold = "楷体", base_size, False
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p.paragraph_format.line_spacing = Pt(24)
        p.paragraph_format.first_line_indent = Pt(28)
        p.paragraph_format.left_indent = Pt(28)
        p.paragraph_format.right_indent = Pt(14)
    else:
        font, size, is_bold = base_font, base_size, base_bold or bold

    _clear_content(p)
    run = p.add_run(text)
    _set_run_font(run, font, size, is_bold)


def _expand_multiline(p: Paragraph, value) -> None:
    lines = _normalize_lines(value)
    base_font, base_size, base_bold = _base_run_style(p)

    template_el = copy.deepcopy(p._p)
    for child in list(template_el):
        if child.tag != qn("w:pPr"):
            template_el.remove(child)

    first = True
    anchor = p._p
    for line in lines:
        kind, text, bold = _classify(line)
        if first:
            target = p
            first = False
        else:
            new_el = copy.deepcopy(template_el)
            anchor.addnext(new_el)
            anchor = new_el
            target = Paragraph(new_el, p._parent)
        _format_paragraph(target, kind, base_font, base_size, base_bold, text, bold)


def _replace_inline(p: Paragraph, data: dict) -> None:
    text = p.text
    if not PLACEHOLDER_RE.search(text):
        return

    def substitute(match: re.Match) -> str:
        key = match.group(1).strip()
        if key not in data:
            raise MissingFieldError(key)
        value = data[key]
        if isinstance(value, (list, tuple)):
            value = "\n".join(str(v) for v in value)
        if "\n" in str(value):
            raise ValueError(
                f"字段“{key}”含换行，但它不是独立成段的占位符；请把它单独放一段。"
            )
        return str(value)

    new_text = PLACEHOLDER_RE.sub(substitute, text)
    base_font, base_size, base_bold = _base_run_style(p)
    _clear_content(p)
    run = p.add_run(new_text)
    _set_run_font(run, base_font, base_size, base_bold)


def fill_document_object(doc, data: dict) -> set[str]:
    """填充已打开的 Document；返回使用过的字段集合。"""
    used: set[str] = set()
    paragraphs = list(iter_paragraphs(doc))

    for p in paragraphs:
        text = p.text
        matches = list(PLACEHOLDER_RE.finditer(text))
        if not matches:
            continue
        used.update(m.group(1).strip() for m in matches)

        stripped = text.strip()
        full = PLACEHOLDER_RE.fullmatch(stripped)
        if full:
            key = full.group(1).strip()
            if key not in data:
                raise MissingFieldError(key)
            value = data[key]
            value_str = "\n".join(str(v) for v in value) if isinstance(value, (list, tuple)) else str(value)
            if "\n" in value_str:
                _expand_multiline(p, value)
            else:
                _replace_inline(p, data)
        else:
            _replace_inline(p, data)

    leftovers: list[str] = []
    for p in iter_paragraphs(doc):
        leftovers.extend(m.group(1).strip() for m in PLACEHOLDER_RE.finditer(p.text))
    if leftovers:
        raise UnresolvedPlaceholderError("仍有未替换占位符：" + "、".join(sorted(set(leftovers))))
    return used


def fill_document(template: str | Path, output: str | Path, data: dict) -> set[str]:
    template = Path(template)
    output = Path(output)
    doc = Document(str(template))
    used = fill_document_object(doc, data)
    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output))
    return used


if __name__ == "__main__":
    import argparse
    import json

    parser = argparse.ArgumentParser(description="用 JSON 数据填充 DOCX 模板")
    parser.add_argument("template")
    parser.add_argument("output")
    parser.add_argument("data", help="JSON 文件路径")
    args = parser.parse_args()
    with open(args.data, encoding="utf-8") as fh:
        payload = json.load(fh)
    used = fill_document(args.template, args.output, payload)
    print(f"已生成：{args.output}（替换 {len(used)} 个字段）")
