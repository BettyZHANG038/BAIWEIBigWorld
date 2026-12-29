#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""案件报结：按 case.json 的“案件类别”调用对应的诉讼类 / 非诉讼类模板，一次生成一套报结材料。

用法（在仓库根或任何目录执行）：
    python skills/case-closing/scripts/build_case.py <case-dir>
    python skills/case-closing/scripts/build_case.py <case-dir> --force
    python skills/case-closing/scripts/build_case.py <case-dir> --validate-only

诉讼类输出（<case-dir>/output/）：
    01-案卷归档清单（诉讼类）.docx
    02-办案小结.docx
    03-卷宗封面（诉讼类）.docx
    04-律所报结考评表.docx

非诉讼类输出（<case-dir>/output/）：
    01-案卷归档清单（非诉讼类）.docx
    02-办案小结.docx
    03-卷宗封面（非诉讼类）.docx
    04-律所报结考评表.docx

隐私：只读取本机 case.json 和 config/profile.json；只写入本 skill 的 cases/<id>/output/。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[3]
SKILL_DIR = Path(__file__).resolve().parents[1]
TEMPLATES = SKILL_DIR / "templates"
sys.path.insert(0, str(ROOT / "tools"))
VENDOR = ROOT / "tools" / "_vendor"
if VENDOR.is_dir():
    sys.path.insert(0, str(VENDOR))

try:
    from docx import Document
    from docx_fill import fill_document, iter_paragraphs
    from output_naming import labeled_name
except ImportError as exc:  # pragma: no cover
    print("缺少 python-docx。请运行 ./setup.sh 或安装 requirements.txt。", file=sys.stderr)
    raise SystemExit(1) from exc

PLACEHOLDER_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")

OUTPUTS_BY_TYPE = {
    "诉讼类": [
        ("archive-list-litigation.docx", "01-案卷归档清单（诉讼类）.docx"),
        ("case-summary.docx", "02-办案小结.docx"),
        ("file-cover-litigation.docx", "03-卷宗封面（诉讼类）.docx"),
        ("performance-review.docx", "04-律所报结考评表.docx"),
    ],
    "非诉讼类": [
        ("archive-list-nonlitigation.docx", "01-案卷归档清单（非诉讼类）.docx"),
        ("case-summary.docx", "02-办案小结.docx"),
        ("file-cover-nonlitigation.docx", "03-卷宗封面（非诉讼类）.docx"),
        ("performance-review.docx", "04-律所报结考评表.docx"),
    ],
}

TYPE_ALIASES = {
    "诉讼类": "诉讼类", "诉讼": "诉讼类", "litigation": "诉讼类",
    "非诉讼类": "非诉讼类", "非诉类": "非诉讼类", "非诉": "非诉讼类",
    "非诉讼": "非诉讼类", "nonlitigation": "非诉讼类", "non-litigation": "非诉讼类",
}


def load_json(path: Path) -> dict:
    with path.open(encoding="utf-8-sig") as fh:
        return json.load(fh)


def placeholder_keys(outputs) -> set[str]:
    keys: set[str] = set()
    for template, _ in outputs:
        doc = Document(str(TEMPLATES / template))
        for p in iter_paragraphs(doc):
            keys.update(m.group(1).strip() for m in PLACEHOLDER_RE.finditer(p.text))
    return keys


def deep_merge(profile: dict, case: dict) -> dict:
    data = dict(profile)
    data.update(case)
    return data


def parse_date(value: str):
    value = str(value).strip()
    m = re.match(r"^(\d{4})\s*[.\-/年]\s*(\d{1,2})\s*[.\-/月]\s*(\d{1,2})\s*日?$", value)
    if not m:
        return None
    y, mo, day = (int(x) for x in m.groups())
    if not (1 <= mo <= 12 and 1 <= day <= 31):
        return None
    return y, mo, day


def fmt_dot(value: str) -> str:
    d = parse_date(value)
    if not d:
        return str(value).strip()
    return f"{d[0]}.{d[1]:02d}.{d[2]:02d}"


def fmt_cn(value: str) -> str:
    d = parse_date(value)
    if not d:
        return str(value).strip()
    return f"{d[0]}年{d[1]:02d}月{d[2]:02d}日"


def prepare(case: dict, profile: dict) -> tuple[dict, list[str], list[str], list[tuple[str, str]], str]:
    """补默认值、判断诉讼/非诉、校验、格式化日期。

    返回 (data, errors, warnings, outputs, case_type)
    """
    data = deep_merge(profile, case)
    errors: list[str] = []

    raw_type = str(data.get("案件类别", "")).strip() or "诉讼类"
    case_type = TYPE_ALIASES.get(raw_type.lower() if raw_type.isascii() else raw_type)
    if not case_type:
        errors.append("“案件类别”只能是“诉讼类”或“非诉讼类”。")
        case_type = "诉讼类"
    data["案件类别"] = case_type
    outputs = OUTPUTS_BY_TYPE[case_type]

    # 可以安全推导的默认值（只从明确字段推导，不是编造）
    if not str(data.get("案卷名称", "")).strip():
        data["案卷名称"] = data.get("委托人", "")
    if not str(data.get("立卷人", "")).strip():
        data["立卷人"] = data.get("代理律师姓名", "")
    if not str(data.get("办案小结落款日期", "")).strip():
        data["办案小结落款日期"] = data.get("归档日期", "")
    # 本所口径：案卷编号 / 卷宗编号 = 合同编号（用户 2026-12-25 确认）
    for no_key in ("案卷编号", "卷宗编号"):
        if not str(data.get(no_key, "")).strip():
            data[no_key] = data.get("合同编号", "")
    if not str(data.get("案件性质", "")).strip():
        data["案件性质"] = "民事案件"

    if case_type == "诉讼类":
        if not str(data.get("客户类型", "")).strip():
            data["客户类型"] = "自然人"
    else:
        # 非诉类模板/办案小结需要这些栏位；没有法院、审级就如实写“无/不适用”
        if not str(data.get("非诉类别", "")).strip():
            data["非诉类别"] = "民事"
        if not str(data.get("审级", "")).strip():
            data["审级"] = "不适用"
        if not str(data.get("管辖法院/仲裁委", "")).strip():
            data["管辖法院/仲裁委"] = "无"
        if not str(data.get("办结结果", "")).strip():
            data["办结结果"] = data.get("承办结果", "")

    # 正文/列表类必填内容
    for key in ("案情简介", "办案经过"):
        value = data.get(key)
        if not isinstance(value, list) or not [x for x in value if str(x).strip()]:
            errors.append(f"缺少必填内容：{key}（应为按时间顺序的字符串数组）")
    outcome = data.get("承办结果")
    if not outcome or (isinstance(outcome, list) and not any(str(x).strip() for x in outcome)):
        errors.append("缺少必填内容：承办结果")

    # 日期归一化：诉讼类封面/清单用 2026.11.27；非诉类封面用 2026年11月27日；落款用中文
    if case_type == "诉讼类":
        data["收案日期"] = fmt_dot(data.get("收案日期", ""))
        data["结案日期"] = fmt_dot(data.get("结案日期", ""))
    else:
        data["收案日期"] = fmt_cn(data.get("收案日期", ""))
        data["结案日期"] = fmt_cn(data.get("结案日期", ""))
    data["归档日期"] = fmt_dot(data.get("归档日期", ""))
    data["办案小结落款日期"] = fmt_cn(data.get("办案小结落款日期", ""))

    # 时间顺序提示（不阻断）
    warnings: list[str] = []
    dates = {k: parse_date(str(case.get(k, ""))) for k in ("收案日期", "结案日期", "归档日期")}
    if dates["收案日期"] and dates["结案日期"] and dates["收案日期"] > dates["结案日期"]:
        warnings.append("收案日期晚于结案日期，请核对。")
    if dates["结案日期"] and dates["归档日期"] and dates["结案日期"] > dates["归档日期"]:
        warnings.append("结案日期晚于归档日期，请核对。")

    # 所选分支模板里的占位符都必须有非空值（不留下 {{...}}）
    for key in sorted(placeholder_keys(outputs)):
        if key not in data:
            errors.append(f"case.json / profile 缺少模板字段：{key}")
        elif not isinstance(data[key], (list, dict)) and not str(data[key]).strip():
            errors.append(f"模板字段为空：{key}")

    return data, errors, warnings, outputs, case_type


def scan_warnings(path: Path) -> list[str]:
    doc = Document(str(path))
    text = "\n".join(p.text for p in iter_paragraphs(doc))
    warnings: list[str] = []
    for marker in ("【待核实】", "【待填写", "待核实", "{{", "}}"):
        if marker in text:
            warnings.append(f"{path.name} 含“{marker}”，请律师核对")
    return warnings


def main() -> int:
    parser = argparse.ArgumentParser(description="案件报结：按诉讼/非诉类别生成对应报结四件套")
    parser.add_argument("case_dir", help="skills/case-closing/cases/<case-id>")
    parser.add_argument("--force", action="store_true", help="覆盖同目录下已生成的报结文件")
    parser.add_argument("--validate-only", action="store_true", help="只校验 case.json，不生成")
    parser.add_argument("--profile", default=str(ROOT / "config" / "profile.json"))
    parser.add_argument("--label", help="多当事人时填当事人备注（如 杨女士），输出文件名自动带该备注")
    args = parser.parse_args()

    case_dir = Path(args.case_dir)
    if not case_dir.is_absolute():
        candidate = (Path.cwd() / case_dir).resolve()
        if candidate.exists():
            case_dir = candidate
        else:
            case_dir = (ROOT / case_dir).resolve()
    case_dir = case_dir.resolve()
    cases_root = (SKILL_DIR / "cases").resolve()
    try:
        case_dir.relative_to(cases_root)
    except ValueError:
        print(f"安全限制：案件目录必须在 {cases_root} 下：{case_dir}", file=sys.stderr)
        return 1

    case_file = case_dir / "case.json"
    if not case_file.is_file():
        print(f"找不到 {case_file}。请先按 SKILL.md 新建案件并填写。", file=sys.stderr)
        return 1
    profile_file = Path(args.profile).expanduser()
    if not profile_file.is_file():
        print(f"找不到本机律师配置：{profile_file}\n请先按 setup 生成 config/profile.json 并填写。",
              file=sys.stderr)
        return 1

    profile = load_json(profile_file)
    case = load_json(case_file)
    data, errors, warnings, outputs, case_type = prepare(case, profile)

    if errors:
        print("校验未通过：", file=sys.stderr)
        for e in errors:
            print("  ✗ " + e, file=sys.stderr)
        return 2
    for w in warnings:
        print("  ! " + w)

    print(f"案件类别：{case_type} → 使用对应模板")
    if args.validate_only:
        print("校验通过（未生成文件）。")
        return 0

    out_dir = case_dir / "output"
    outputs = [(t, labeled_name(n, args.label)) for t, n in outputs]
    destinations = [out_dir / name for _, name in outputs]
    if not args.force and any(p.exists() for p in destinations):
        print("输出已存在。请确认是否覆盖（加 --force），或换一个 case-id。", file=sys.stderr)
        return 1
    out_dir.mkdir(parents=True, exist_ok=True)

    all_warnings: list[str] = list(warnings)
    for template, out_name in outputs:
        target = out_dir / out_name
        fill_document(TEMPLATES / template, target, data)
        print("已生成：" + str(target))
        all_warnings.extend(scan_warnings(target))

    if all_warnings:
        print("\n需律师核对（不阻断）：")
        for w in sorted(set(all_warnings)):
            print("  ! " + w)
    print("\n四份报结材料已生成。请按 references/checklist.md 核对；客户信息只在本地 cases/，不要提交到 Git。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
