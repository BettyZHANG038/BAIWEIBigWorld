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
    CHILDREN_EXTRA_WORDS, CHILDREN_ONE_LINE_MAX, LEGAL_ANALYSIS_WORDS,
    PROPERTY_DETAIL_WORDS, SKILL_DIR, SUMMARY_FORBIDDEN, TEMPLATE_DIR,
    clean_profile_value, load_json, load_profile, nonspace_len, validate,
)
from build_diagnosis_ppt import (  # noqa: E402
    _fill_identity_placeholders, _iter_text_shapes, _semantic_snapshot, claim_text,
    find_section, pick_longest_body, slide_style_signature, template_for,
)
import typography as T  # noqa: E402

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
    s07, e07 = find_section(prs_template, "07")
    optional07 = set(range(s07 + 2, e07 + 1))  # 07 成功案例内容页（1-based）
    allowed_changes = {11, 12, 14, 16, 17} | optional07
    prs = Presentation(str(deck))
    if len(prs.slides) != len(prs_template.slides):
        # 仅替换07且新案例页数不同：之后的页序号顺延，仅核对07之前的固定页。
        allowed_changes = {11, 12, 14, 16, 17} | set(range(s07 + 2, len(prs_template.slides) + 1))
    baseline = _semantic_snapshot(prs_template, allowed_changes)
    after = _semantic_snapshot(prs, set(range(1, len(prs.slides) + 1)) - set(baseline))
    if baseline != after:
        changed = [i for i in baseline if baseline.get(i) != after.get(i)]
        errors.append("PPT 非目标页面被改动：" + "、".join(map(str, changed)))
    if len(prs.slides) != len(prs_template.slides):
        print(f"  · PPT 共{len(prs.slides)}页（模板{len(prs_template.slides)}页；如已按授权替换07，页数可变化）")
    else:
        printable = "\n".join(
            sh.text_frame.text for i in range(1, len(prs.slides) + 1)
            if i not in optional07
            for sh in _iter_text_shapes(prs.slides[i - 1].shapes)
        )
        if any(x in printable for x in ("{{", "}}", "【待填写】")):
            errors.append("PPT 存在未替换占位符")
    # 02 板块第9页锦旗照片：标题与三张照片须与模板一致（两套模板标题略有差异）
    flag_slide = prs.slides[8]
    flag_text = "\n".join(sh.text_frame.text for sh in _iter_text_shapes(flag_slide.shapes))
    if "锦旗照片" not in flag_text:
        errors.append("PPT 第9页缺少锦旗照片标题")
    if sum(1 for sh in flag_slide.shapes if sh.shape_type == 13) != 4:
        errors.append("PPT 第9页锦旗照片数量与模板不一致（应为背景图+3张锦旗照片）")
    # 04 核心诉求：两套模板与所有交付统一
    claim_slide_text = "\n".join(sh.text_frame.text for sh in _iter_text_shapes(prs.slides[13].shapes))
    if claim_text(data) not in claim_slide_text:
        errors.append(f"PPT 04 核心诉求未统一为“{claim_text(data)}”")
    # 03 第11页案情：面对客户的「您」视角，写婚姻事实/关键矛盾/现状；不写诉求、法律分析、财产明细
    summary_slide_text = "\n".join(sh.text_frame.text for sh in _iter_text_shapes(prs.slides[10].shapes))
    if "您" not in summary_slide_text:
        errors.append("PPT 03 案情页应为面对客户的“您”视角")
    for word in SUMMARY_FORBIDDEN:
        if word in summary_slide_text:
            errors.append(f"PPT 03 案情页出现诉求表述“{word}”：该页只陈述婚姻事实与关键矛盾")
            break
    for word in LEGAL_ANALYSIS_WORDS:
        if word in summary_slide_text:
            errors.append(f"PPT 03 案情页出现法律分析表述“{word}”：该页不写任何法律分析")
            break
    for word in PROPERTY_DETAIL_WORDS:
        if word in summary_slide_text:
            errors.append(f"PPT 03 第11页出现财产明细“{word}”：该页只写婚姻时间线、关键事实与关键矛盾")
            break
    # 03 第12页子女情况：只写一句，不加任何其他内容
    children_slide = prs.slides[11]
    children_shapes = [
        sh for sh in _iter_text_shapes(children_slide.shapes)
        if ("育有" in sh.text_frame.text or "未生育" in sh.text_frame.text)
        and sh.text_frame.text.strip() not in ("子女情况", "财产情况（当事人陈述财产情况）")
    ]
    if len(children_shapes) != 1:
        errors.append("PPT 03 第12页子女情况文本框未找到或不唯一")
    else:
        children_text = children_shapes[0].text_frame.text.strip()
        if norm(children_text) != norm(data["children"]):
            errors.append("PPT 03 第12页子女情况与 case.json 不一致，或写入了其他附加内容")
        elif nonspace_len(children_text) > CHILDREN_ONE_LINE_MAX or any(x in children_text for x in CHILDREN_EXTRA_WORDS):
            errors.append("PPT 03 第12页子女情况只写一句（如“婚内育有一子，现22岁。”），不加任何其他内容")
    # 05 第16页：情感层面按本案写；财产/子女层面固定沿用模板原文；不写法律层面分析
    analysis_slide_text = "\n".join(sh.text_frame.text for sh in _iter_text_shapes(prs.slides[15].shapes))
    for word in LEGAL_ANALYSIS_WORDS:
        if word in analysis_slide_text:
            errors.append(f"PPT 05 情感层面出现法律层面表述“{word}”")
    tpl_body = pick_longest_body(prs_template.slides[15], 120)
    tpl_paras = [p.text.strip() for p in tpl_body.text_frame.paragraphs]

    def _fixed_block(label: str) -> str:
        i = next((k for k, t in enumerate(tpl_paras) if t == label), None)
        return tpl_paras[i + 1] if i is not None and i + 1 < len(tpl_paras) else ""

    for label in ("财产层面", "子女层面"):
        block = _fixed_block(label)
        if block and norm(block) not in norm(analysis_slide_text):
            errors.append(f"PPT 05 {label}未与模板逐字一致（该层面固定沿用模板原文）")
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
    if norm(data["analysis"]["emotion"])[:30] not in nt:
        errors.append("PPT 05 情感层面未完整写入")
    # 第17页综合总结固定沿用模板：字体、内容、格式（含位置尺寸、段落属性）全部一致
    template_prs = Presentation(str(template_for(data["plan"])))
    if slide_style_signature(prs.slides[16]) != slide_style_signature(template_prs.slides[16]):
        errors.append("PPT 第17页综合总结与模板不一致：字体、内容、格式须全部保持模板原貌")
    if any(x in target_text for x in ("{{", "}}", "【待填写】")):
        errors.append("PPT 目标页存在占位符")
    # 字体/格式标准：严格按《婚姻诊断书字体标注版》——仅微软雅黑/宋体 + 主题 Arial/微软雅黑，
    # 关键页字号/首行缩进/行距达标，文字无溢出压叠。
    for x in T.audit_deck(prs):
        errors.append("PPT 字体/格式不符合字体标注版：" + x)

    if errors:
        print("诊断交付校验未通过：")
        for x in dict.fromkeys(errors):
            print("  ✗ " + x)
        return 1
    print("诊断交付校验通过：")
    print(f"  · DOCX：客户案情约 {nonspace_len(data['client_facts'])} 字；情绪 {len(data['emotions'])} 项；第四部分方案同模板，差异化价值{'已按本案写入' if data['differentiation'] else '沿用模板'}。")
    print(f"  · PPT：{len(prs.slides)} 页；03 案情/子女/财产与 05 情感层面已写入；05 财产/子女层面、第17页综合总结与模板逐字一致；其余固定页面语义与模板一致（07 按可选素材例外检查）。")
    print("  · PPT 字体/格式：仅 微软雅黑 / 宋体（主题 Arial + 微软雅黑）；标题·标签·强调微软雅黑、正文宋体；字号/缩进/行距符合字体标注版，无溢出压叠。")
    print("  · 未写入任何文件。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
