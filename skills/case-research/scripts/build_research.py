#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""skill4 · 案例研判：从 case.json 六段正文渲染可复制的 output/案例研判.docx。

用法：
    python scripts/build_research.py cases/2026-12-31-刘女士
    python scripts/build_research.py <case-dir> --label 刘女士 --force

case.json 是唯一真源；改研判内容请改 case.json 再重新生成，不要直接改输出文件。
输出为纯文本段落的 Word：无图片、无文本框、无表格、无文档保护，六段可直接选中复制。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parent.parent
ROOT = SKILL_DIR.parent.parent
sys.path.insert(0, str(ROOT / "tools"))
VENDOR = ROOT / "tools" / "_vendor"
if VENDOR.is_dir():
    sys.path.insert(0, str(VENDOR))
from output_naming import labeled_name  # noqa: E402

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
except ImportError:  # pragma: no cover
    print("缺少 python-docx。请运行 ./setup.sh 或安装 requirements.txt。", file=sys.stderr)
    raise SystemExit(1)

SECTIONS = ["核心争议事实", "案件特殊点", "办案难点", "核心策略", "办案亮点", "办案结果"]
PLACEHOLDERS = ("{{", "}}", "【待填写】", "待核实")
LABEL_FONT = "微软雅黑"
BODY_FONT = "宋体"
FONT_SIZE = 12  # 小四，便于阅读与复制


def _set_run_font(run, font: str) -> None:
    """同时设置拉丁与东亚字体，避免 Word 打开后中文被替换显示。"""
    run.font.name = font
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        from docx.oxml import OxmlElement
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:eastAsia"), font)
    rfonts.set(qn("w:cs"), font)


def _new_document():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)  # A4
    sec.top_margin = sec.bottom_margin = Cm(2.54)
    sec.left_margin = sec.right_margin = Cm(3.17)

    normal = doc.styles["Normal"]
    normal.font.name = BODY_FONT
    normal.font.size = Pt(FONT_SIZE)
    normal_rpr = normal.element.get_or_add_rPr()
    rfonts = normal_rpr.rFonts
    if rfonts is None:
        from docx.oxml import OxmlElement
        rfonts = OxmlElement("w:rFonts")
        normal_rpr.insert(0, rfonts)
    rfonts.set(qn("w:eastAsia"), BODY_FONT)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.first_line_indent = Pt(0)
    return doc


def render_docx(bodies: list[str]) -> Document:
    """六段各成一个普通文本段落：标签加粗，正文常规；不含任何非可选中元素。"""
    doc = _new_document()
    for name, body in zip(SECTIONS, bodies):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.first_line_indent = Pt(0)
        label = p.add_run(f"【{name}】")
        label.bold = True
        _set_run_font(label, LABEL_FONT)
        text = p.add_run(body)
        _set_run_font(text, BODY_FONT)
    return doc


def main() -> int:
    ap = argparse.ArgumentParser(description="从 case.json 生成可复制的六段式案例研判 Word")
    ap.add_argument("case_dir", help="本机案件目录")
    ap.add_argument("--label", help="多当事人任务时的当事人称谓备注")
    ap.add_argument("--force", action="store_true", help="覆盖已存在的输出文件")
    args = ap.parse_args()

    case_dir = Path(args.case_dir)
    if not case_dir.is_absolute():
        case_dir = SKILL_DIR / case_dir
    case_file = case_dir / "case.json"
    if not case_file.is_file():
        print(f"找不到 {case_file}；请先运行 fetch_entry.py 生成骨架并填入六段正文。", file=sys.stderr)
        return 2
    data = json.loads(case_file.read_text(encoding="utf-8"))

    errors = []
    bodies = []
    for name in SECTIONS:
        body = str(data.get(name, "")).strip()
        if not body:
            errors.append(f"case.json 缺少【{name}】正文")
        for bad in PLACEHOLDERS:
            if bad in body:
                errors.append(f"【{name}】残留占位符/未核实标记：{bad}")
        bodies.append(body)
    if errors:
        print("未生成，case.json 不合规：", file=sys.stderr)
        for e in errors:
            print("  ✗ " + e, file=sys.stderr)
        return 1

    out_dir = case_dir / "output"
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / labeled_name("案例研判.docx", args.label)
    if out.is_file() and not args.force:
        print(f"输出已存在：{out}；需要覆盖请加 --force。", file=sys.stderr)
        return 3
    render_docx(bodies).save(str(out))
    n = len(re.sub(r"\s", "", "".join(bodies)))
    print(f"已生成 {out}（正文 {n} 字，六段齐全，可直接选中复制）")
    print(f"下一步：python scripts/verify_research.py {args.case_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
