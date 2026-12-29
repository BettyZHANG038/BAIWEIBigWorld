#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""离婚诉讼 skill：从 case.json 生成本地文书。

用法（在仓库根执行）：
    python skills/divorce-litigation/scripts/build_case.py <case-dir>

读取：
    config/profile.json                 本机律师身份（gitignored）
    <case-dir>/case.json                本案事实（gitignored）
    templates/complaint-element.generic.docx  （由 complaint-element.docx 新版格式全参数化，供生成器使用）
    templates/argument.docx
    templates/evidence-list.docx
    templates/pretrial-training.template.docx（当 case.json 填有庭前培训字段）

写入：
    <case-dir>/output/01-民事起诉状（要素式）.docx
    <case-dir>/output/02-代理词.docx
    <case-dir>/output/03-证据清单.docx（证据清单非空时）
    <case-dir>/output/04-庭前培训.docx（庭前培训字段非空时）
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[3]
SKILL_DIR = Path(__file__).resolve().parents[1]
TEMPLATES = SKILL_DIR / "templates"
COMPLAINT_TEMPLATE = TEMPLATES / "complaint-element.generic.docx"
sys.path.insert(0, str(ROOT / "tools"))
VENDOR = ROOT / "tools" / "_vendor"
if VENDOR.is_dir():
    sys.path.insert(0, str(VENDOR))

try:
    from docx import Document
    from docx_fill import fill_document, fill_document_object, iter_paragraphs
    from output_naming import labeled_name
    from build_pretraining import (
        TRAINING_FIELDS,
        build as build_training,
        has_training_data,
        normalize as normalize_training,
        validation_errors as training_errors,
    )
except ImportError as exc:  # pragma: no cover
    print("缺少 python-docx。请安装：python -m pip install -r requirements.txt", file=sys.stderr)
    raise SystemExit(1) from exc


def load_json(path: Path) -> dict:
    with path.open(encoding="utf-8-sig") as fh:
        return json.load(fh)


def deep_merge(profile: dict, case: dict) -> dict:
    """profile 提供律师字段，case 覆盖其余。case 里的空律师字段不覆盖 profile。"""
    merged = dict(profile)
    for key, value in case.items():
        if key in profile and (value is None or str(value).strip() == ""):
            continue
        merged[key] = value
    return merged


def check_missing(data: dict) -> list[str]:
    missing = []
    for key, value in data.items():
        if key.startswith("_") or key in {
            "证据清单", "证据序号", "证据名称", "证明目的", "证据页数", *TRAINING_FIELDS,
        }:
            continue
        if isinstance(value, str) and not value.strip():
            missing.append(key)
    return missing


def _set_cell_text(cell, text: str) -> None:
    p = cell.paragraphs[0]
    if p.runs:
        p.runs[0].text = text
        for extra in p.runs[1:]:
            extra._r.getparent().remove(extra._r)
    else:
        p.add_run(text)


def build_evidence(data: dict, items: list, out: Path) -> None:
    doc = Document(str(TEMPLATES / "evidence-list.docx"))
    table = doc.tables[0]
    base_tr = copy.deepcopy(table.rows[1]._tr)

    for idx, item in enumerate(items):
        missing = [k for k in ("证据名称", "证明目的") if not str(item.get(k, "")).strip()]
        if missing:
            raise ValueError(f"证据清单第 {idx + 1} 项缺少：{'、'.join(missing)}")
        if idx == 0:
            row = table.rows[1]
        else:
            table._tbl.append(copy.deepcopy(base_tr))
            row = table.rows[-1]
        values = [
            str(item.get("证据序号", idx + 1)),
            str(item["证据名称"]),
            str(item["证明目的"]),
            str(item.get("证据页数", "—") or "—"),
        ]
        for cell, value in zip(row.cells, values):
            _set_cell_text(cell, value)

    fill_document_object(doc, data)  # 副标题、落款等 {{原告姓名}} 等
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))


def content_quality_warnings(data: dict) -> list[str]:
    """结构一致性：同类文书至少应保持相同的论证骨架与法条引用。只提示，不阻断。"""
    warnings: list[str] = []
    body = str(data.get("代理词正文", ""))
    for marker in ("## 一、", "## 二、", "## 三、", "## 四、", "## 五、"):
        if marker not in body:
            warnings.append(f"代理词正文缺少顶层章节标记：{marker.strip()}")
    if "第一千零七十九条" not in body:
        warnings.append("代理词正文没有引用《民法典》第一千零七十九条")
    if "以上代理意见" not in body:
        warnings.append("代理词正文末尾缺少“以上代理意见……”的收束语")
    facts = str(data.get("婚姻事实", ""))
    if "**一、" not in facts:
        warnings.append("婚姻事实未用 **一、小标题** 的方式分节")
    if facts.count("**") < 6:
        warnings.append("婚姻事实少于 3 个加粗小标题（本模板默认 7 个层次）")
    return warnings


def scan_warnings(path: Path) -> list[str]:
    doc = Document(str(path))
    text = "\n".join(p.text for p in iter_paragraphs(doc))
    warns = []
    for marker in ("【待核实】", "×××", "【待填写"):
        if marker in text:
            warns.append(f"{path.name} 仍含“{marker}”")
    if "{{" in text or "}}" in text:
        warns.append(f"{path.name} 含未替换的占位符")
    return warns


def main() -> int:
    parser = argparse.ArgumentParser(description="生成离婚诉讼文书（本地）")
    parser.add_argument("case_dir", help="skills/divorce-litigation/cases/<case-id>")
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
    try:
        case_dir.relative_to((SKILL_DIR / "cases").resolve())
    except ValueError:
        print(f"安全限制：案件目录必须在 {SKILL_DIR / 'cases'} 下：{case_dir}", file=sys.stderr)
        return 1

    case_file = case_dir / "case.json"
    if not case_file.is_file():
        print(f"找不到 {case_file}。请先用 tools/new_case.py 建案并填写。", file=sys.stderr)
        return 1
    profile_file = Path(args.profile).expanduser()
    if not profile_file.is_file():
        print(f"找不到本机律师配置：{profile_file}\n"
              f"请把 config/profile.example.json 复制为 config/profile.json 并填写一次。", file=sys.stderr)
        return 1

    profile = load_json(profile_file)
    case = load_json(case_file)
    if "【待填写" in json.dumps(profile, ensure_ascii=False):
        print("config/profile.json 仍有【待填写】字段，请先填写律师身份。", file=sys.stderr)
        return 1

    data = deep_merge(profile, case)
    missing = check_missing(data)
    if missing:
        print("case.json 以下字段为空，请补充（或写【待核实】）：", file=sys.stderr)
        for key in missing:
            print("  - " + key)
        return 1
    training_requested = has_training_data(case)
    if training_requested:
        problems = training_errors(normalize_training(data))
        if problems:
            print("庭前培训内容校验未通过：", file=sys.stderr)
            for item in problems:
                print("  - " + item, file=sys.stderr)
            return 1

    out_dir = case_dir / "output"
    out_dir.mkdir(parents=True, exist_ok=True)

    produced: list[Path] = []

    complaint = out_dir / labeled_name("01-民事起诉状（要素式）.docx", args.label)
    fill_document(COMPLAINT_TEMPLATE, complaint, data)
    produced.append(complaint)

    argument = out_dir / labeled_name("02-代理词.docx", args.label)
    fill_document(TEMPLATES / "argument.docx", argument, data)
    produced.append(argument)

    evidence_items = case.get("证据清单") or []
    evidence_path = out_dir / labeled_name("03-证据清单.docx", args.label)
    if isinstance(evidence_items, list) and evidence_items:
        build_evidence(data, evidence_items, evidence_path)
        produced.append(evidence_path)
    else:
        print("提示：case.json 的“证据清单”为空，跳过 03-证据清单.docx。")

    if training_requested:
        training_path = build_training(case_dir, force=True, label=args.label)
        produced.append(training_path)
    else:
        print("提示：case.json 的庭前培训字段为空，跳过 04-庭前培训.docx。")

    warnings: list[str] = []
    for path in produced:
        warnings.extend(scan_warnings(path))
    warnings.extend(content_quality_warnings(data))

    print("已生成：")
    for path in produced:
        print("  " + str(path))
    if warnings:
        print("\n需律师核对（不阻断初稿）：")
        for w in warnings:
            print("  ! " + w)
    print("\n提醒：客户信息不得进入非模板入库文件；不要 git add -f；请逐项核对本案事实、诉请、证据与模板占位符，并按 references/checklist.md 复核后再提交法院。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
