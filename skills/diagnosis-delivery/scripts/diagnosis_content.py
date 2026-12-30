# -*- coding: utf-8 -*-
"""诊断交付：读取一份 case.json，同时规范化为文档与 PPT 所需的内容。

真实客户资料只应位于本机 cases/ 或获授权的私密库；本模块不记录、不打印客户原文。
"""
from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

EMOTIONS = ("愤怒", "内耗", "恐惧", "害怕")
# 04 核心诉求（PPT）与「客户目标」（DOCX）统一口径；无子女时去掉「子女」
FIXED_CLAIM = "和平离婚，妥善处理财产及子女抚养问题"
FIXED_CLAIM_NO_CHILD = "和平离婚，妥善处理财产问题"
FIXED_GOAL = FIXED_CLAIM
FIXED_STRATEGY = "谈判争取最优解、诉讼兜底"
# 两套脱敏模板：离婚常规（默认）与「先和后离」（先签协议锁定权益、再修复关系）；页面结构/06/07 不同，
# 但字体格式已统一为《婚姻诊断书字体标注版》（见 typography.py）。
# DOCX「方案：」行统一固定为「谈判为主，诉讼兜底」；PPT 06 办案思路按各自模板固定
PLAN_TEMPLATES = {
    "离婚常规": {
        "strategy": FIXED_STRATEGY,
        "docx_plan_line": "方案：谈判为主，诉讼 兜底。",
        "pptx": "diagnosis-deck.template.pptx",
    },
    "先和后离": {
        "strategy": "先和后离、协议保障、关系修复",
        "docx_plan_line": "方案：谈判为主，诉讼 兜底。",
        "pptx": "diagnosis-deck-reconcile-first.template.pptx",
    },
}
PROPERTY_LABELS = ["房产", "车辆", "存款、公积金", "基金、股票", "公司股权、经营性资产", "债权债务"]
BANNED_IN_PPT = ["否则", "不然", "只会", "必将", "注定", "净身出户", "身败名裂", "一无所有", "彻底毁掉", "报复", "惩罚"]
PLACEHOLDER_MARKERS = ("【待填写", "____", "XX", "××", "{{", "}}")

# 05 案件分析：财产层面、子女层面固定沿用所选模板原文；仅情感层面按本案写（参考模板逻辑，以婚姻咨询师身份梳理婚姻深层原因）。
# 05 情感层面不得出现法律层面分析（法律结论、程序、证据与权益计算口径）
LEGAL_ANALYSIS_WORDS = [
    "彩礼返还", "共同财产分割", "分割比例", "产权归属", "共同还贷", "房屋归属", "经济补偿",
    "抚养费标准", "抚养权归属", "证据链", "举证", "保全财产", "财产保全", "诉讼", "司法",
    "法条", "民法典", "法院", "判决", "连带责任", "债务承担", "协议效力", "待核实",
]
# 财产情况六项只简述事实、不写法律分析（「待核实」是允许的未知标记，不在此列）
PROPERTY_LEGAL_WORDS = [w for w in LEGAL_ANALYSIS_WORDS if w != "待核实"]
# 03 案情页（面对客户「您」的视角）：不写诉求、不写法律分析、不写财产明细
SUMMARY_FORBIDDEN = ["诉求", "希望", "要求离婚", "主张", "争取抚养", "想要", "愿意", "不同意"]
# 03 第11页只写婚姻时间线、关键事实与关键矛盾，不写财产详细情况；财产明细统一放第12页六项
PROPERTY_DETAIL_WORDS = [
    "万元", "元", "持股", "股权", "存款", "公积金", "保单", "首付", "产权", "法人",
    "基金", "股票", "彩礼", "五金", "债权债务", "债务", "房贷", "贷款", "首饰", "镯", "项链", "黄金",
]
# 03 第12页子女情况只写一句，如「婚内育有一子，现22岁。」
CHILDREN_ONE_LINE_MAX = 30
CHILDREN_EXTRA_WORDS = ("；", ";", "您", "你", "抚养", "希望", "诉求", "安排", "照顾", "协助", "就读", "照料")

SKILL_DIR = Path(__file__).resolve().parents[1]
TEMPLATE_DIR = SKILL_DIR / "templates"
REPO_ROOT = SKILL_DIR.parents[1]


def nonspace_len(text: str) -> int:
    return len(re.sub(r"\s", "", str(text).replace("**", "")))


def _clean(text: Any) -> str:
    return str(text or "").strip()


def load_json(path: str | Path) -> dict:
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def normalize(raw: dict) -> dict:
    """把中文案件字段映射成文档/PPT内部字段。不修改原始文件。"""
    def as_list(value: Any) -> list[str]:
        if isinstance(value, str):
            return [x.strip() for x in re.split(r"\n\s*\n|\n", value) if x.strip()]
        if isinstance(value, list):
            return [_clean(x) for x in value if _clean(x)]
        return []

    ppt = raw.get("展示PPT") or {}
    a = ppt.get("案件分析") or {}
    props = []
    for item in ppt.get("财产情况") or []:
        if isinstance(item, dict):
            props.append({"label": _clean(item.get("项目")), "value": _clean(item.get("内容"))})
    emotions = []
    for item in raw.get("情绪分析") or []:
        if isinstance(item, dict):
            label = _clean(item.get("情绪"))
            text = _clean(item.get("分析")).replace("\r\n", "\n").replace("\r", "\n")
            if "\n" in text:
                text = "".join(x.strip() for x in text.splitlines())
            emotions.append({"label": label, "text": text})
    differentiation = _clean(raw.get("差异化价值"))
    if differentiation:
        differentiation = re.sub(r"^差异化价值[：:]\s*", "", differentiation)
        differentiation = "".join(line.strip() for line in differentiation.splitlines())
    plan = _clean(raw.get("PPT模板")) or "离婚常规"
    if plan not in PLAN_TEMPLATES:
        raise ValueError(f"未知 PPT模板「{plan}」，可选：{'、'.join(PLAN_TEMPLATES)}")
    return {
        "plan": plan,
        "plan_strategy": PLAN_TEMPLATES[plan]["strategy"],
        "plan_line": PLAN_TEMPLATES[plan]["docx_plan_line"],
        "client_name": _clean(raw.get("客户称谓")),
        "subtitle": _clean(raw.get("副标题")),
        "report_month": _clean(raw.get("报告月份")),
        "goal": _clean(raw.get("客户目标")),
        "client_facts": re.sub(r"\s+", " ", _clean(raw.get("客户案情"))),
        "emotions": emotions,
        "differentiation": differentiation,
        "case_summary": as_list(ppt.get("案件基本情况")),
        "children": _clean(ppt.get("子女情况")),
        "property": props,
        "analysis": {
            "emotion": _clean(a.get("情感层面")),
            "property": _clean(a.get("财产层面")),
            "children": _clean(a.get("子女层面")),
        },
        # 仅兼容旧 case.json；第17页综合总结固定沿用模板，不再由该字段驱动
        "conclusion": as_list(ppt.get("总结")),
    }


def validate(raw: dict) -> tuple[list[str], list[str], dict]:
    errors: list[str] = []
    warnings: list[str] = []
    data = normalize(raw)

    def check_placeholders(label: str, value: Any) -> None:
        text = str(value or "")
        if any(x in text for x in PLACEHOLDER_MARKERS):
            errors.append(f"{label} 仍有待填写/占位内容")

    name = data["client_name"]
    if not re.fullmatch(r"[\u4e00-\u9fa5A-Za-z0-9]{1,6}(女士|先生)", name):
        errors.append("客户称谓须为脱敏称谓，如“李女士”“王先生”")
    check_placeholders("客户称谓", name)
    subtitle = data["subtitle"]
    if not subtitle:
        errors.append("副标题不能为空")
    check_placeholders("副标题", subtitle)
    if data["goal"] != FIXED_GOAL:
        errors.append(f"客户目标统一为“{FIXED_GOAL}”，不要自行改写")
    month = data["report_month"]
    if not re.fullmatch(r"\d{4}\s*年\s*(0?[1-9]|1[0-2])\s*月", month):
        errors.append("报告月份须为“YYYY年M月”，例如 2026年12月")
    check_placeholders("报告月份", month)

    # 一、案情分析与服务方案文档
    facts = data["client_facts"]
    n_facts = nonspace_len(facts)
    if not facts:
        errors.append("客户案情不能为空")
    else:
        if n_facts > 200:
            errors.append(f"客户案情 {n_facts} 字，须控制在200字以内（1-200字）")
        elif n_facts < 100:
            warnings.append(f"客户案情 {n_facts} 字，偏短；建议约150-200字")
        if any(p in facts for p in ("您", "你", "我")):
            errors.append("客户案情必须用第三人称，不使用“我/你/您”")
        check_placeholders("客户案情", facts)
    emotions = data["emotions"]
    if not 1 <= len(emotions) <= 4:
        errors.append("情绪分析须选择1项主情绪，可按需补1-2项次要情绪，全体不超过4项")
    seen = set()
    for i, e in enumerate(emotions, 1):
        label, text = e["label"], e["text"]
        if label not in EMOTIONS:
            errors.append(f"情绪分析第{i}项只能从：{'、'.join(EMOTIONS)} 中选择")
        if label in seen:
            errors.append(f"情绪分析第{i}项与前面重复：{label}")
        seen.add(label)
        if len(text) < 20:
            errors.append(f"情绪分析第{i}项（{label or '未命名'}）内容过短，须结合本案事实套用该情绪的处理重点")
        elif nonspace_len(text) > 200:
            errors.append(f"情绪分析第{i}项（{label or '未命名'}）{nonspace_len(text)} 字，须控制在200字以内（1-200字）")
        check_placeholders(f"情绪分析第{i}项", text)
    if len(emotions) > 2:
        warnings.append("建议只突出1项主情绪、必要时加1项次要情绪；情绪过多会分散客户注意力")
    if emotions and emotions[0]["label"] != "恐惧":
        warnings.append("情绪首选“恐惧”（用户口径）；如案情事实确实更支持其他主情绪可保留，请确认已按对应处理重点填写")
    if data["differentiation"]:
        check_placeholders("差异化价值", data["differentiation"])
    else:
        warnings.append("未填写差异化价值，服务方案将沿用模板默认；请根据主情绪及对应律师价值补充")

    # 二、婚姻诊断书 PPT：只有 03/05 内容由本文件生成
    summary = data["case_summary"]
    n_sum = sum(nonspace_len(p) for p in summary)
    if not summary:
        errors.append("展示PPT.案件基本情况不能为空")
    elif n_sum > 200:
        errors.append(f"PPT案件基本情况 {n_sum} 字，超过200字，请精简为1-200字")
    elif n_sum < 80:
        warnings.append(f"PPT案件基本情况 {n_sum} 字，偏短；建议约120-200字")
    if summary and "您" not in "".join(summary):
        warnings.append("PPT案件基本情况建议用面对客户的“您”视角叙述")
    for i, p in enumerate(summary, 1):
        check_placeholders(f"展示PPT.案件基本情况第{i}段", p)
        for word in SUMMARY_FORBIDDEN:
            if word in p:
                errors.append(
                    f"展示PPT.案件基本情况第{i}段出现诉求表述“{word}”：03 案情页只以面对客户的视角按时间线"
                    "（相识、结婚、生育、户籍、婚后重要矛盾、如今现状）陈述婚姻事实，不写当事人诉求"
                )
                break
        for word in LEGAL_ANALYSIS_WORDS:
            if word in p:
                errors.append(
                    f"展示PPT.案件基本情况第{i}段出现法律分析表述“{word}”：03 案情页不写任何法律分析"
                )
                break
        for word in PROPERTY_DETAIL_WORDS:
            if word in p:
                errors.append(
                    f"展示PPT.案件基本情况第{i}段出现财产明细“{word}”：第11页不写财产详细情况，"
                    "只着重陈述婚姻时间线、关键事实与关键矛盾；财产明细统一放第12页六项"
                )
                break

    children = data["children"]
    if not children:
        errors.append("展示PPT.子女情况不能为空；无子女可写“婚后未生育子女。”")
    else:
        check_placeholders("展示PPT.子女情况", children)
        if nonspace_len(children) > CHILDREN_ONE_LINE_MAX or any(x in children for x in CHILDREN_EXTRA_WORDS):
            errors.append(
                "展示PPT.子女情况只写一句（如“婚内育有一子，现22岁。”），"
                "不加抚养安排、照护现状、诉求等任何其他内容"
            )
        elif "育有" not in children and "未生育" not in children:
            warnings.append("展示PPT.子女情况建议采用“婚内育有一子，现22岁。”句式")

    prop = data["property"]
    if len(prop) != 6:
        errors.append("展示PPT.财产情况必须正好6项，依次为：" + "、".join(PROPERTY_LABELS))
    else:
        for i, item in enumerate(prop):
            if item["label"] != PROPERTY_LABELS[i]:
                errors.append(f"财产情况第{i+1}项项目名须为“{PROPERTY_LABELS[i]}”")
            if not item["value"]:
                errors.append(f"财产情况第{i+1}项内容不能为空；无则写“无”，不明写“待核实”")
            check_placeholders(f"展示PPT.财产情况.{PROPERTY_LABELS[i]}", item["value"])
            for word in PROPERTY_LEGAL_WORDS:
                if word in item["value"]:
                    errors.append(
                        f"财产情况第{i+1}项出现法律分析表述“{word}”；财产情况只简述事实，"
                        "不写法律分析，未知写“待核实”"
                    )
                    break

    # 05 第16页：仅情感层面按本案写；财产层面、子女层面固定沿用所选模板原文（不由 case.json 驱动）
    emotion_text = data["analysis"]["emotion"]
    n_emotion = nonspace_len(emotion_text)
    if not emotion_text:
        errors.append("展示PPT.案件分析.情感层面不能为空")
    elif not 200 <= n_emotion <= 300:
        errors.append(f"PPT案件分析.情感层面 {n_emotion} 字，须200-300字")
    check_placeholders("PPT案件分析.情感层面", emotion_text)
    for word in LEGAL_ANALYSIS_WORDS:
        if word in emotion_text:
            errors.append(f"PPT案件分析.情感层面出现法律层面表述“{word}”；05 情感层面不写任何法律层面分析")

    # 第17页综合总结固定沿用模板（字体、内容、格式全部一致），不由 case.json 驱动；
    # 兼容保留 conclusion 字段读取，但不再校验、不参与任何输出。
    ppt_text = "\n".join(summary) + "\n" + emotion_text
    for word in BANNED_IN_PPT:
        if word in ppt_text:
            warnings.append(f"PPT出现可能构成负面衬托的词“{word}”，请改为正面表述")
    # 03 案情页与 05 情感层面对客户统一称“您”
    if re.search(r"她|(?<!其)他", emotion_text):
        warnings.append("PPT 05 情感层面出现“她/他”，请确认不是指代客户；对客户统一称“您”")
    return errors, warnings, data


def load_profile() -> dict:
    path = REPO_ROOT / "config" / "profile.json"
    if not path.is_file():
        raise FileNotFoundError(f"找不到本机律师配置：{path}")
    return load_json(path)


def clean_profile_value(value: Any) -> str:
    s = _clean(value)
    if len(s) >= 2 and s[0] == "【" and s[-1] == "】":
        s = s[1:-1].strip()
    return s
