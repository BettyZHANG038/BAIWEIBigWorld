#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""只读校验诊断交付：字数、固定段落、PPT其他页、占位符及本地输出位置。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from docx import Document
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parents[3] / "tools"))
from output_naming import find_output  # noqa: E402
from diagnosis_content import (  # noqa: E402
    SKILL_DIR, TEMPLATE_DIR, clean_profile_value, load_json, load_profile, nonspace_len, validate,
)
from build_diagnosis_ppt import (  # noqa: E402
    _fill_identity_placeholders, _iter_text_shapes, _semantic_snapshot, template_for,
)

DOCX_TEMPLATE = TEMPLATE_DIR / "case-analysis.template.docx"
SECTION4_TITLE = "四　我们提供的方案及差异化价值"


def norm(text: str) -> str:
    return re.sub(r"\s+", "", str(text).replace("**", ""))


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="只读校验诊断交付")
    ap.add_argument("case_dir")
    ap.add_argument("--label", help="多当事人时的当事人备注（如 杨女士），用于定位带备注输出")
    args = ap.parse_args(argv)
    case_dir = Path(args.case_dir)
    if not case_dir.is_absolute():
        case_dir = (Path.cwd() / case_dir).resolve()
        if not case_dir.exists():
            case_dir = (SKILL_DIR / "cases" / case_dir.name).resolve()
    case_dir = case_dir.resolve()
    try:
        case_dir.relative_to((SKILL_DIR / "cases").resolve())
    except ValueError:
        print("校验失败：不是本 skill cases/ 下的案件目录")
        return 1
    errors: list[str] = []
    raw = load_json(case_dir / "case.json")
    e, w, data = validate(raw)
    errors.extend(e)
    for x in w:
        print("  ! " + x)
    out_dir = case_dir / "output"
    brief = find_output(out_dir, "01-案情分析与服务方案.docx", args.label)
    deck = find_output(out_dir, "02-婚姻诊断书.pptx", args.label)
    if brief is None:
        errors.append("缺少输出：01-案情分析与服务方案.docx（或带当事人备注的同名文件）")
    if deck is None:
        errors.append("缺少输出：02-婚姻诊断书.pptx（或带当事人备注的同名文件）")
    if errors:
        for x in errors:
            print("  ✗ " + x)
        return 1

    # ---------- DOCX ----------
    d = Document(str(brief))
    d_text = "\n".join(p.text for p in d.paragraphs)
    for p in d.paragraphs:
        if any(x in p.text for x in ("{{", "}}", "【待填写")):
            errors.append("DOCX 存在未替换占位符")
            break
    template_doc = Document(str(DOCX_TEMPLATE))
    try:
        s_new = next(i for i, p in enumerate(d.paragraphs) if p.text == SECTION4_TITLE)
        s_old = next(i for i, p in enumerate(template_doc.paragraphs) if p.text == SECTION4_TITLE)
        expected_tail = [p.text for p in template_doc.paragraphs[s_old:]]
        expected_tail = [
            (data["plan_line"] if text.startswith("方案：")
             else ("差异化价值：" + data["differentiation"]) if (text.startswith("差异化价值") and data["differentiation"])
             else text)
            for text in expected_tail
        ]
        if [p.text for p in d.paragraphs[s_new:]] != expected_tail:
            errors.append("DOCX 第四部分与预期不一致（方案应同模板，差异化价值应按 case.json 写入）")
    except StopIteration:
        errors.append("DOCX 找不到第四节固定标题")
    if not any(data["goal"] in p.text for p in d.paragraphs):
        errors.append("DOCX 中未见统一客户目标")
    for key in ("client_facts",):
        if norm(data[key])[:40] not in norm(d_text):
            errors.append("DOCX 未写入填写的客户案情")
    for emo in data["emotions"]:
        if emo["label"] not in d_text or norm(re.sub(rf"^{re.escape(emo['label'])}[：:]\s*", "", emo["text"]))[:30] not in norm(d_text):
            errors.append(f"DOCX 情绪分析未写入：{emo['label']}")
    # 文档不应残留模板里的旧情绪标签/旧目标；只比较可观察的段数。
    expected_emo_count = len(data["emotions"])
    observed_nums = sum(1 for p in d.paragraphs if re.match(r"^[1-4]、\t", p.text))
    if observed_nums != expected_emo_count:
        errors.append(f"DOCX 情绪分析条数 {observed_nums} != {expected_emo_count}")

    # ---------- PPT ----------
    profile = load_profile()
    lawyer = clean_profile_value(profile.get("代理律师姓名"))
    prs_template = Presentation(str(template_for(data["plan"])))
    _fill_identity_placeholders(prs_template, {"{{客户称谓}}": data["client_name"], "{{代理律师姓名}}": lawyer})
    optional07 = {23, 24, 25}
    allowed_changes = {11, 12, 16, 17} | optional07
    prs = Presentation(str(deck))
    if len(prs.slides) != len(prs_template.slides):
        # 仅替换07且新案例页数不同：之后的页序号顺延，仅核对07之前的固定页。
        allowed_changes = {11, 12, 16, 17} | set(range(23, len(prs_template.slides) + 1))
    baseline = _semantic_snapshot(prs_template, allowed_changes)
    after = _semantic_snapshot(prs, set(range(1, len(prs.slides) + 1)) - set(baseline))
    if baseline != after:
        changed = [i for i in baseline if baseline.get(i) != after.get(i)]
        errors.append("PPT 非目标页面被改动：" + "、".join(map(str, changed)))
    if len(prs.slides) != 28:
        print(f"  · PPT 共{len(prs.slides)}页（模板28页；如已按授权替换07，页数可变化）")
    else:
        printable = "\n".join(
            sh.text_frame.text for i in range(1, len(prs.slides) + 1)
            if i not in optional07
            for sh in _iter_text_shapes(prs.slides[i - 1].shapes)
        )
        if any(x in printable for x in ("{{", "}}", "【待填写】")):
            errors.append("PPT 存在未替换占位符")
    # 02 板块第9页锦旗照片合集：标题与三张照片须与模板一致
    flag_slide = prs.slides[8]
    flag_text = "\n".join(sh.text_frame.text for sh in _iter_text_shapes(flag_slide.shapes))
    if "锦旗照片合集" not in flag_text:
        errors.append("PPT 第9页缺少「锦旗照片合集」标题")
    if sum(1 for sh in flag_slide.shapes if sh.shape_type == 13) != 4:
        errors.append("PPT 第9页锦旗照片数量与模板不一致（应为背景图+3张锦旗照片）")
    cover_text = "\n".join(sh.text_frame.text for sh in _iter_text_shapes(prs.slides[0].shapes))
    if data["client_name"] not in cover_text:
        errors.append("PPT 封面客户称谓未更新")
    target_text = "\n".join(
        sh.text_frame.text for i in (11, 12, 16, 17) for sh in _iter_text_shapes(prs.slides[i - 1].shapes)
    )
    nt = norm(target_text)
    for p in data["case_summary"]:
        if norm(p)[:24] not in nt:
            errors.append("PPT 03 案情段落未完整写入")
            break
    if norm(data["children"])[:20] not in nt:
        errors.append("PPT 03 子女情况未写入")
    for item in data["property"]:
        if norm(item["value"])[:20] not in nt:
            errors.append(f"PPT 03 财产情况未写入：{item['label']}")
    for key, label in (("emotion", "情感"), ("property", "财产"), ("children", "子女")):
        if norm(data["analysis"][key])[:30] not in nt:
            errors.append(f"PPT 05 {label}层面未完整写入")
    for p in data["conclusion"]:
        if norm(p)[:24] not in nt:
            errors.append("PPT 05 总结段落未完整写入")
            break
    if any(x in target_text for x in ("{{", "}}", "【待填写】")):
        errors.append("PPT 目标页存在占位符")

    if errors:
        print("诊断交付校验未通过：")
        for x in dict.fromkeys(errors):
            print("  ✗ " + x)
        return 1
    print("诊断交付校验通过：")
    print(f"  · DOCX：客户案情约 {nonspace_len(data['client_facts'])} 字；情绪 {len(data['emotions'])} 项；第四部分方案同模板，差异化价值{'已按本案写入' if data['differentiation'] else '沿用模板'}。")
    print(f"  · PPT：{len(prs.slides)} 页；03/05 已写入；其余固定页面语义与模板一致（07 按可选素材例外检查）。")
    print("  · 未写入任何文件。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
