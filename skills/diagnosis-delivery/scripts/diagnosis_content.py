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
FIXED_GOAL = "妥善处理婚姻、子女财产问题"
FIXED_STRATEGY = "谈判争取最优解、诉讼兜底"
# 两套脱敏模板：离婚常规（默认）与「先和后离」（先签协议锁定权益、再修复关系）
PLAN_TEMPLATES = {
    "离婚常规": {
        "strategy": FIXED_STRATEGY,
        "docx_plan_line": "方案：谈判为主，诉讼 兜底。",
        "pptx": "diagnosis-deck.template.pptx",
    },
    "先和后离": {
        "strategy": "先和后离、协议保障、关系修复",
        "docx_plan_line": "方案：先和后离，协议保障、关系修复。",
        "pptx": "diagnosis-deck-reconcile-first.template.pptx",
    },
}
PROPERTY_LABELS = ["房产", "车辆", "存款、公积金", "基金、股票", "公司股权、经营性资产", "债权债务"]
BANNED_IN_PPT = ["否则", "不然", "只会", "必将", "注定", "净身出户", "身败名裂", "一无所有", "彻底毁掉", "报复", "惩罚"]
PLACEHOLDER_MARKERS = ("【待填写", "____", "XX", "××", "{{", "}}")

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
        if not 180 <= n_facts <= 240:
            errors.append(f"客户案情 {n_facts} 字，须控制在约200字（允许180-240字，不含空白）")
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
        check_placeholders(f"情绪分析第{i}项", text)
    if len(emotions) > 2:
        warnings.append("建议只突出1项主情绪、必要时加1项次要情绪；情绪过多会分散客户注意力")
    if data["differentiation"]:
        check_placeholders("差异化价值", data["differentiation"])
    else:
        warnings.append("未填写差异化价值，服务方案将沿用模板默认；请根据主情绪及对应律师价值补充")

    # 二、婚姻诊断书 PPT：只有 03/05 内容由本文件生成
    summary = data["case_summary"]
    n_sum = sum(nonspace_len(p) for p in summary)
    if not summary:
        errors.append("展示PPT.案件基本情况不能为空")
    elif n_sum > 400:
        errors.append(f"PPT案件基本情况 {n_sum} 字，超过400字，请精简为330-400字")
    elif n_sum < 300:
        warnings.append(f"PPT案件基本情况 {n_sum} 字，偏短；模板版式建议330-400字")
    for i, p in enumerate(summary, 1):
        check_placeholders(f"展示PPT.案件基本情况第{i}段", p)
        if any(x in p for x in ("我",)):
            warnings.append("PPT案件基本情况以“您”称呼客户，避免第一人称“我”")

    if not data["children"]:
        errors.append("展示PPT.子女情况不能为空；无子女可写“婚后未生育子女。”")
    check_placeholders("展示PPT.子女情况", data["children"])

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

    for key, label in (("emotion", "情感"), ("property", "财产"), ("children", "子女")):
        text = data["analysis"][key]
        n = nonspace_len(text)
        if not text:
            errors.append(f"展示PPT.案件分析.{label}层面不能为空")
        elif not 200 <= n <= 300:
            errors.append(f"PPT案件分析.{label}层面 {n} 字，须200-300字")
        check_placeholders(f"PPT案件分析.{label}层面", text)

    conclusion = data["conclusion"]
    n_con = sum(nonspace_len(p) for p in conclusion)
    if not conclusion:
        errors.append("展示PPT.总结不能为空")
    elif not 450 <= n_con <= 700:
        errors.append(f"PPT总结 {n_con} 字，须450-700字")
    if conclusion and data["plan_strategy"] not in conclusion[-1]:
        errors.append(f"PPT总结末段必须包含所选模板（{data['plan']}）对应的方案名称“{data['plan_strategy']}”")
    for i, p in enumerate(conclusion, 1):
        check_placeholders(f"展示PPT.总结第{i}段", p)

    ppt_text = "\n".join(summary) + "\n" + "\n".join(data["analysis"].values()) + "\n" + "\n".join(conclusion)
    for word in BANNED_IN_PPT:
        if word in ppt_text:
            warnings.append(f"PPT出现可能构成负面衬托的词“{word}”，请改为正面表述")
    if re.search(r"她|(?<!其)他", ppt_text):
        warnings.append("PPT正文出现“她/他”，请确认不是指代客户；对客户统一称“您”")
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
