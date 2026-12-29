#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""离婚诉讼 skill：从 case.json 生成《庭前培训》。

用法（在仓库根执行）：
    python skills/divorce-litigation/scripts/build_pretraining.py <case-dir> [--force]

读取：
    <case-dir>/case.json
    templates/pretrial-training.template.docx

写入：
    <case-dir>/output/04-庭前培训.docx

客户事实只落在本机案件目录；模板只保留占位符与公开的庭审常识。
"""

from __future__ import annotations

import argparse
import copy
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[3]
SKILL_DIR = Path(__file__).resolve().parents[1]
TEMPLATE = SKILL_DIR / "templates" / "pretrial-training.template.docx"

sys.path.insert(0, str(ROOT / "tools"))
VENDOR = ROOT / "tools" / "_vendor"
if VENDOR.is_dir() and str(VENDOR) not in sys.path:
    sys.path.insert(0, str(VENDOR))
from docx import Document  # noqa: E402
from docx_fill import fill_document  # noqa: E402
from output_naming import labeled_name  # noqa: E402

TRAINING_FIELDS = [
    "庭前培训·开庭时间",
    "庭前培训·举证要点",
    "庭前培训·法庭调查",
    "庭前培训·最后陈述",
    "庭前培训·调解方案",
]
REQUIRED_FIELDS = ["原告姓名", "被告姓名", "法院名称", *TRAINING_FIELDS]


def load_json(path: Path) -> dict:
    with path.open(encoding="utf-8-sig") as handle:
        return json.load(handle)


def normalize(data: dict) -> dict:
    """把字段值规范为字符串；数组按行连接，便于模板展开。"""
    result = copy.deepcopy(data)
    for key in TRAINING_FIELDS:
        value = result.get(key)
        if isinstance(value, (list, tuple)):
            result[key] = "\n".join(str(item).strip() for item in value)
        elif value is not None:
            result[key] = str(value).strip()
    return result


def validation_errors(data: dict) -> list[str]:
    errors: list[str] = []
    for key in REQUIRED_FIELDS:
        value = str(data.get(key) or "").strip()
        if not value:
            errors.append(f"缺少字段或为空：{key}")
        elif any(marker in value for marker in ("【待填写", "{{", "}}", "____")):
            errors.append(f"{key} 仍有待填写或占位内容")
    return errors


def has_training_data(case: dict) -> bool:
    return any(str(case.get(key) or "").strip() for key in TRAINING_FIELDS)


def build(case_dir: str | Path, *, force: bool = False, label: str | None = None) -> Path:
    case_dir = Path(case_dir).resolve()
    case_file = case_dir / "case.json"
    if not case_file.is_file():
        raise FileNotFoundError(f"找不到 {case_file}")
    data = normalize(load_json(case_file))
    errors = validation_errors(data)
    if errors:
        raise ValueError("庭前培训内容校验未通过：\n" + "\n".join("  - " + item for item in errors))

    out = case_dir / "output" / labeled_name("04-庭前培训.docx", label)
    if out.exists() and not force:
        raise FileExistsError(f"输出已存在：{out}（加 --force 覆盖）")
    out.parent.mkdir(parents=True, exist_ok=True)
    fill_document(TEMPLATE, out, data)

    check = Document(str(out))
    text = "\n".join(p.text for p in check.paragraphs)
    if "{{" in text or "}}" in text:
        raise RuntimeError("内部校验失败：庭前培训仍有未替换占位符")
    if "【待填写" in text:
        raise RuntimeError("内部校验失败：庭前培训仍有待填写内容")
    check.core_properties.title = f"庭前培训｜{data['原告姓名']}与{data['被告姓名']}离婚纠纷"
    check.core_properties.author = "BAIWEIBigWorld"
    check.core_properties.last_modified_by = "BAIWEIBigWorld"
    check.save(str(out))
    return out


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="生成离婚诉讼《庭前培训》")
    parser.add_argument("case_dir", help="skills/divorce-litigation/cases/<case-id>")
    parser.add_argument("--force", action="store_true", help="覆盖已存在的 04-庭前培训.docx")
    parser.add_argument("--label", help="多当事人时填当事人备注（如 杨女士），输出文件名自动带该备注")
    args = parser.parse_args(argv)

    case_dir = Path(args.case_dir)
    if not case_dir.is_absolute():
        candidate = (Path.cwd() / case_dir).resolve()
        if candidate.exists():
            case_dir = candidate
        else:
            case_dir = (SKILL_DIR / "cases" / Path(args.case_dir).name).resolve()
    case_dir = case_dir.resolve()
    try:
        case_dir.relative_to((SKILL_DIR / "cases").resolve())
    except ValueError:
        print(f"安全限制：案件目录必须在 {SKILL_DIR / 'cases'} 下：{case_dir}", file=sys.stderr)
        return 1

    try:
        out = build(case_dir, force=args.force, label=args.label)
    except Exception as exc:  # noqa: BLE001
        print("生成失败：" + str(exc), file=sys.stderr)
        return 1
    print("已生成：" + str(out))
    print("提醒：问答只陈述真实事实；请律师逐项核对答案、金额与庭审策略后再交给当事人。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
