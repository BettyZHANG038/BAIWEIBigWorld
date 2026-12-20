#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""仓库自检：规则入口、skill 元数据、模板占位符、隐私状态。

用法：python tools/lint.py
"""

from __future__ import annotations

import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
from build_skills_page import verify_page  # noqa: E402
from gitutil import find_git, run_git  # noqa: E402

VENDOR = ROOT / "tools" / "_vendor"
if VENDOR.is_dir() and str(VENDOR) not in sys.path:
    sys.path.insert(0, str(VENDOR))
SLUG_RE = re.compile(r"^[a-z0-9]+(?:-[a-z0-9]+)*$")
PLACEHOLDER_RE = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")

EXPECTED_ADAPTERS = [
    "AGENTS.md", "CLAUDE.md", "GEMINI.md", ".agents.md",
    ".github/copilot-instructions.md", ".cursor/rules/000-baiwei.mdc",
]


def read_frontmatter(text: str) -> dict:
    """极简 YAML frontmatter 读取：支持标量和 >-/| 折叠/字面块。"""
    if not text.startswith("---"):
        return {}
    end = text.find("\n---", 3)
    if end == -1:
        return {}
    lines = text[3:end].splitlines()
    result: dict[str, str] = {}
    i = 0
    while i < len(lines):
        line = lines[i]
        if not line.strip() or line.startswith((" ", "\t", "#")) or ":" not in line:
            i += 1
            continue
        key, _, rest = line.partition(":")
        key, rest = key.strip(), rest.strip()
        if rest in (">", ">-", "|", "|-"):
            folded = rest.startswith(">")
            i += 1
            parts: list[str] = []
            while i < len(lines) and (lines[i].startswith((" ", "\t")) or not lines[i].strip()):
                parts.append(lines[i].strip())
                i += 1
            joined = " ".join(p for p in parts if p) if folded else "\n".join(parts).strip()
            result[key] = joined
        else:
            result[key] = rest.strip('"').strip("'")
            i += 1
    return result


def main() -> int:
    errors: list[str] = []
    warnings: list[str] = []

    for name in EXPECTED_ADAPTERS:
        if not (ROOT / name).is_file():
            errors.append(f"缺少规则入口：{name}")

    agents = (ROOT / "AGENTS.md").read_text(encoding="utf-8") if (ROOT / "AGENTS.md").is_file() else ""
    for needle in ("隐私红线", "SSOT", "setup.py", "cases/"):
        if needle not in agents:
            errors.append(f"AGENTS.md 缺少关键约定：{needle}")

    gitignore = (ROOT / ".gitignore").read_text(encoding="utf-8") if (ROOT / ".gitignore").is_file() else ""
    for needle in ("/skills/*/cases/", "*.docx", "config/profile.json"):
        if needle not in gitignore:
            errors.append(f".gitignore 缺少隐私规则：{needle}")

    try:
        have_docx = importlib.util.find_spec("docx") is not None
    except Exception:  # noqa: BLE001
        have_docx = False

    skills = sorted(p for p in (ROOT / "skills").iterdir()
                    if p.is_dir() and (p / "SKILL.md").is_file()) if (ROOT / "skills").is_dir() else []
    if not skills:
        errors.append("skills/ 下没有 skill")

    for skill in skills:
        text = (skill / "SKILL.md").read_text(encoding="utf-8")
        fm = read_frontmatter(text)
        if not fm.get("name"):
            errors.append(f"{skill.name}/SKILL.md 缺少 frontmatter name")
        elif fm["name"] != skill.name:
            errors.append(f"{skill.name}/SKILL.md 的 name 与目录不一致：{fm['name']}")
        elif not SLUG_RE.match(fm["name"]):
            errors.append(f"skill name 不合规（应 lower-hyphen）：{fm['name']}")
        desc = fm.get("description", "")
        if len(desc) < 10 or "待填写" in desc:
            errors.append(f"{skill.name}/SKILL.md 缺少可用的 description")
        if "隐私" not in text:
            warnings.append(f"{skill.name}/SKILL.md 未提到隐私边界")
        if not (skill / "templates").is_dir():
            errors.append(f"{skill.name} 缺少 templates/")
        if not (skill / "cases").is_dir():
            warnings.append(f"{skill.name}/cases/ 尚未创建（运行 setup.py）")

        case_template = skill / "templates" / "case.template.json"
        keys: set[str] = set()
        if case_template.is_file():
            try:
                keys = set(json.loads(case_template.read_text(encoding="utf-8")).keys())
            except json.JSONDecodeError as exc:
                errors.append(f"{case_template} 不是合法 JSON：{exc}")
        elif list((skill / "templates").glob("*.docx")):
            warnings.append(f"{skill.name} 有 DOCX 模板但没有 templates/case.template.json")
        # 律师身份字段来自本机 config/profile.json（模板中由 profile.example 的键提供）
        profile_example = ROOT / "config" / "profile.example.json"
        if profile_example.is_file():
            try:
                keys |= set(json.loads(profile_example.read_text(encoding="utf-8")).keys())
            except json.JSONDecodeError:
                pass

        if have_docx:
            from docx import Document
            try:
                sys.path.insert(0, str(ROOT / "tools"))
                from docx_fill import iter_paragraphs
            except Exception:  # noqa: BLE001
                iter_paragraphs = None
            for docx_file in sorted((skill / "templates").glob("*.docx")):
                try:
                    doc = Document(str(docx_file))
                except Exception as exc:  # noqa: BLE001
                    errors.append(f"无法打开模板 {docx_file.name}: {exc}")
                    continue
                if iter_paragraphs is None:
                    continue
                used = {m.group(1).strip() for p in iter_paragraphs(doc)
                        for m in PLACEHOLDER_RE.finditer(p.text)}
                if not used:
                    warnings.append(f"模板 {docx_file.name} 没有占位符（确认这是纯格式说明？）")
                missing = sorted(used - keys)
                if missing and case_template.is_file():
                    errors.append(f"{docx_file.name} 使用了 case.template.json 中不存在的字段：" + "、".join(missing))
        else:
            warnings.append("当前 Python 未安装 python-docx，跳过模板内容检查")

    # 用 Git 检查是否有被跟踪的客户资料
    git = find_git()
    if git:
        tracked = run_git(ROOT, "ls-files")
        if tracked.returncode == 0:
            bad = []
            for f in tracked.stdout.splitlines():
                low = f.lower()
                if (("/cases/" in "/" + f) or ("/output/" in "/" + f)
                        or f == "config/profile.json" or low.startswith(".env")):
                    bad.append(f)
                if low.endswith((".docx", ".pdf", ".doc")) and "/templates/" not in f:
                    bad.append(f)
            for f in sorted(set(bad)):
                errors.append(f"Git 已跟踪疑似私密文件：{f}")
    else:
        warnings.append("未找到可用的 git，跳过已跟踪文件检查")

    page_issues = verify_page(ROOT)
    if page_issues:
        errors.extend(page_issues)
    else:
        print("技能手册：已与当前 skill 同步")

    print(f"skills: {', '.join(s.name for s in skills) or '无'}")
    for w in warnings:
        print("  ! " + w)
    if errors:
        print("\n自检未通过：")
        for e in errors:
            print("  ✗ " + e)
        return 1
    print("自检通过。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
