#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""诊断交付：从同一份 case.json 生成《案情分析与服务方案》和《婚姻诊断书》PPT。

用法：
    python skills/diagnosis-delivery/scripts/build_delivery.py <case-dir> [--force] [--donor07 素材.pptx]
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parents[3] / "tools"))
from diagnosis_content import SKILL_DIR, load_json, nonspace_len, validate  # noqa: E402
from build_case_analysis import build as build_brief  # noqa: E402
from build_diagnosis_ppt import build_delivery_ppt  # noqa: E402
from output_naming import labeled_name  # noqa: E402


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="诊断交付：生成案情分析与服务方案、婚姻诊断书")
    parser.add_argument("case_dir", help="本 skill cases/<case-id> 目录")
    parser.add_argument("--force", action="store_true", help="覆盖同目录下已生成的两份文件")
    parser.add_argument("--donor07", help="可选：仅在找到更合适的本地成功案例时，用该 PPTX 整体替换07节")
    parser.add_argument("--validate-only", action="store_true", help="只校验 case.json 内容，不生成")
    parser.add_argument("--label", help="多当事人时填当事人备注（如 杨女士），输出文件名自动带该备注")
    args = parser.parse_args(argv)

    cases_root = (SKILL_DIR / "cases").resolve()
    case_dir = Path(args.case_dir)
    if not case_dir.is_absolute():
        case_dir = (Path.cwd() / case_dir).resolve()
        if not case_dir.exists():
            case_dir = (cases_root / Path(args.case_dir).name).resolve()
    case_dir = case_dir.resolve()
    try:
        case_dir.relative_to(cases_root)
    except ValueError:
        print(f"安全限制：案件目录必须在本 skill 的 cases/ 下：{cases_root}", file=sys.stderr)
        return 1
    content = case_dir / "case.json"
    if not content.is_file():
        print(f"找不到 {content}，请先创建并填写 case.json。", file=sys.stderr)
        return 1

    raw = load_json(content)
    errors, warnings, data = validate(raw)
    if errors:
        print("内容校验未通过：", file=sys.stderr)
        for e in errors:
            print("  ✗ " + e, file=sys.stderr)
        return 2
    for w in warnings:
        print("  ! " + w)
    if args.validate_only:
        print("内容校验通过。")
        return 0

    out_dir = case_dir / "output"
    brief_path = out_dir / labeled_name("01-案情分析与服务方案.docx", args.label)
    deck_path = out_dir / labeled_name("02-婚姻诊断书.pptx", args.label)
    if not args.force and (brief_path.exists() or deck_path.exists()):
        print("输出已存在。请确认是否覆盖（加 --force），或换一个 case-id。", file=sys.stderr)
        return 1
    out_dir.mkdir(parents=True, exist_ok=True)
    try:
        build_brief(content, brief_path, force=True)
        print("已生成：" + str(brief_path))
        build_delivery_ppt(content, deck_path, force=True, donor07=args.donor07)
        print("已生成：" + str(deck_path))
    except Exception as exc:  # noqa: BLE001
        print("生成失败：" + str(exc), file=sys.stderr)
        return 1
    print(
        "完成：客户案情 %d字；PPT案情 %d字；三层分析 %d/%d/%d字；总结 %d字"
        % (
            nonspace_len(data["client_facts"]),
            sum(nonspace_len(p) for p in data["case_summary"]),
            *(nonspace_len(data["analysis"][k]) for k in ("emotion", "property", "children")),
            sum(nonspace_len(p) for p in data["conclusion"]),
        )
    )
    print("提醒：事实、金额及材料须律师核对；本文件系 AI 辅助制作，不构成结果承诺。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
