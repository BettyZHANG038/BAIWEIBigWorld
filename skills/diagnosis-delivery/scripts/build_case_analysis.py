#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按“案情分析与服务方案”模板生成单页 DOCX。

只改：副标题、报告月份、客户案情、客户目标、情绪标签与情绪分析；
第四部分只允许按本案主情绪替换“差异化价值”正文，“方案”正文逐段保留模板原文。
"""
from __future__ import annotations

import argparse
import copy
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.text.paragraph import Paragraph

sys.path.insert(0, str(Path(__file__).resolve().parent))
from diagnosis_content import FIXED_GOAL, TEMPLATE_DIR, load_json, validate  # noqa: E402

TEMPLATE = TEMPLATE_DIR / "case-analysis.template.docx"
SECTION4_TITLE = "四　我们提供的方案及差异化价值"


def _replace_single_run(paragraph: Paragraph, text: str) -> None:
    if not paragraph.runs:
        raise ValueError(f"模板段落没有文字样式：{paragraph.text!r}")
    paragraph.runs[0].text = text
    for run in paragraph.runs[1:]:
        run._r.getparent().remove(run._r)


def _format_report_month(value: str) -> str:
    m = re.fullmatch(r"\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*", value)
    if not m:
        raise ValueError("报告月份须为 YYYY年M月")
    return f"{m.group(1)} 年 {int(m.group(2))} 月"


def _replace_differentiation(paragraph: Paragraph, body: str) -> None:
    """只换“差异化价值”正文，保留标签的原有样式。"""
    runs = paragraph.runs
    if len(runs) >= 2 and runs[0].text.strip() == "差异化价值":
        runs[0].text = "差异化价值"
        runs[1].text = "：" + body
        for extra in runs[2:]:
            extra._r.getparent().remove(extra._r)
        return
    _replace_single_run(paragraph, "差异化价值：" + body)


def build(content_path: str | Path, out_path: str | Path, *, force: bool = False) -> Path:
    raw = load_json(content_path)
    errors, warnings, data = validate(raw)
    if errors:
        raise ValueError("内容校验未通过：\n" + "\n".join("  - " + x for x in errors))
    for warning in warnings:
        if any(k in warning for k in ("客户案情", "情绪分析", "情绪", "副标题", "报告月份", "客户目标")):
            print("  ! " + warning)

    out = Path(out_path)
    if out.exists() and not force:
        raise FileExistsError(f"输出已存在：{out}（加 --force 覆盖）")
    out.parent.mkdir(parents=True, exist_ok=True)

    doc = Document(str(TEMPLATE))
    paras = doc.paragraphs
    if len(paras) < 14 or any(x.text != SECTION4_TITLE for x in paras if x.text.startswith("四")):
        raise ValueError("文档模板结构异常：找不到第四节固定标题")
    fixed_tail = [p.text for p in paras[11:]]
    expected_tail = [
        (data["plan_line"] if text.startswith("方案：") else text)
        for text in fixed_tail
    ]
    plan_para = next((p for p in paras[11:] if p.text.startswith("方案：")), None)
    if plan_para is None:
        raise ValueError("文档模板结构异常：找不到“方案：”行")
    _replace_single_run(plan_para, data["plan_line"])
    if data["differentiation"]:
        if not any(text.startswith("差异化价值") for text in expected_tail):
            raise ValueError("文档模板结构异常：找不到差异化价值段")
        expected_tail = [
            ("差异化价值：" + data["differentiation"]) if text.startswith("差异化价值") else text
            for text in expected_tail
        ]

    # 抬头与标题区
    subtitle = data["subtitle"]
    if not subtitle.startswith("——"):
        subtitle = "——" + subtitle.lstrip("-— ")
    _replace_single_run(paras[1], subtitle)
    _replace_single_run(paras[2], "承办：婚姻家事团队　　" + _format_report_month(data["report_month"]))

    # 一、客户案情（第三人称，约200字）
    _replace_single_run(paras[4], data["client_facts"])

    # 二、客户目标：统一固定
    goal_runs = paras[6].runs
    if len(goal_runs) < 2:
        raise ValueError("模板客户目标段格式异常")
    goal_runs[0].text = "目标"
    goal_runs[1].text = f"：{FIXED_GOAL}"
    for extra in goal_runs[2:]:
        extra.text = ""

    # 三、客户情绪：主情绪加粗着色，其余放括号；每个分析项各占一段
    emos = data["emotions"]
    label_runs = paras[8].runs
    if len(label_runs) < 3:
        raise ValueError("模板情绪标签段格式异常")
    label_runs[0].text = "客户的情绪："
    label_runs[1].text = emos[0]["label"]
    label_runs[2].text = ("+" + "+".join(e["label"] for e in emos[1:])) if len(emos) > 1 else ""
    for extra in label_runs[3:]:
        extra.text = ""

    proto_el = copy.deepcopy(paras[9]._p)
    parent = paras[9]._parent
    anchor = paras[11]._p
    # 删除模板示例的1–2条情绪分析，再按本案内容生成
    for index in (9, 10):
        paras[index]._p.getparent().remove(paras[index]._p)
    for i, e in enumerate(emos, 1):
        new_el = copy.deepcopy(proto_el)
        anchor.addprevious(new_el)
        p = Paragraph(new_el, parent)
        runs = p.runs
        if len(runs) < 3:
            raise ValueError("模板情绪分析段格式异常")
        runs[0].text = f"{i}、\t"
        runs[1].text = e["label"]
        clean_text = re.sub(rf"^{re.escape(e['label'])}[：:]\s*", "", e["text"])
        runs[2].text = "：" + clean_text
        for extra in runs[3:]:
            extra.text = ""

    if data["differentiation"]:
        diff_para = next((p for p in paras[12:] if p.text.startswith("差异化价值")), None)
        if diff_para is None:
            raise ValueError("文档模板结构异常：找不到差异化价值段")
        _replace_differentiation(diff_para, data["differentiation"])

    doc.core_properties.author = "BAIWEIBigWorld"
    doc.core_properties.last_modified_by = "BAIWEIBigWorld"
    doc.save(str(out))

    # 重新打开验证：固定第四节逐段未变，客户姓名等占位符已替换。
    check = Document(str(out))
    start = next(i for i, p in enumerate(check.paragraphs) if p.text == SECTION4_TITLE)
    new_tail = [p.text for p in check.paragraphs[start:]]
    if new_tail != expected_tail:
        raise RuntimeError("内部校验失败：第四部分方案与预期不一致")
    all_text = "\n".join(p.text for p in check.paragraphs) + "\n" + "\n".join(
        p.text for s in check.sections for part in (s.header, s.footer) for p in part.paragraphs
    )
    if "{{" in all_text or "}}" in all_text:
        raise RuntimeError("内部校验失败：仍有未替换占位符")
    return out


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="生成《案情分析与服务方案》DOCX")
    parser.add_argument("--content", required=True, help="案件 case.json")
    parser.add_argument("--out", required=True, help="输出 docx 路径")
    parser.add_argument("--force", action="store_true", help="覆盖已有输出")
    args = parser.parse_args(argv)
    try:
        out = build(args.content, args.out, force=args.force)
    except Exception as exc:  # noqa: BLE001
        print("生成失败：" + str(exc), file=sys.stderr)
        return 1
    print("已生成：" + str(out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
