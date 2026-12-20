#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""新建一个 skill 骨架。

用法：
    python tools/new_skill.py <slug> "<中文名>"
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
from build_skills_page import CatalogError, build_page  # noqa: E402

SLUG_RE = re.compile(r"^[a-z0-9]+(?:-[a-z0-9]+)*$")

SKILL_TEMPLATE = """---
name: {slug}
description: >-
  【待填写：一类什么工作、什么情况下使用、什么情况下不要使用。】
  【待填写：用户会说出哪些触发词。】
metadata:
  title: {title}
  version: "0.1.0"
---

# {title}

## 适用范围

- 适用：【待填写】
- 不适用：【待填写】

## 先读

- 仓库根 `AGENTS.md`（隐私红线与工作流）
- `references/field-guide.md`（字段说明，如已创建）
- `references/checklist.md`

## 输入与输出

- 输入：`cases/<case-id>/case.json`（从 `templates/case.template.json` 复制）
- 输出：`cases/<case-id>/output/`

## 步骤

1. 【待填写】
2. 【待填写】

## 隐私边界

客户信息只允许写入 `cases/<case-id>/` 或用户授权的私密业务库。除按 AGENTS.md 完成隐私处理的模板外，客户信息不上库，不得写入本 SKILL、references、docs 等非模板文件。
"""

CASE_TEMPLATE = {
    "_说明": "复制到 cases/<case-id>/case.json 后填写。未知事实写【待核实】，不要编造。客户端专用字段按本 skill 的 field-guide 增补。",
    "_客户代号": "",
    "_原始陈述": "",
    "文书日期": "",
}

CATALOG_TEMPLATE = {
    "order": 100,
    "category": "待分类",
    "accent": "jade",
    "glyph": "新",
    "opening": "【待填写：律师平常会怎么说这项工作】",
    "tagline": "【待填写：一句白话，说明这项工作替律师解决什么】",
    "summary": "【待填写：说明什么时候使用、会得到什么】",
    "best_for": "【待填写：最适合在什么场景使用】",
    "outputs": [
        {
            "title": "【待填写：交付物名称】",
            "detail": "【待填写：格式或要点】",
        }
    ],
    "phrases": ["【待填写：律师可以怎么说】"],
    "steps": [
        {
            "title": "【待填写：第一步】",
            "detail": "【待填写：这一步做什么】",
        }
    ],
    "cautions": ["【待填写：适用范围、禁止事项或必须由律师确认的边界】"],
    "privacy": "客户信息只保存在本机案件目录或获授权的私密业务库；除完成隐私处理的模板外，不上公开仓库。",
    "prompt": "【待填写：可直接复制给 AI 的完整说法】",
}


def main() -> int:
    parser = argparse.ArgumentParser(description="新建 skill 骨架")
    parser.add_argument("slug")
    parser.add_argument("title")
    args = parser.parse_args()

    if not SLUG_RE.match(args.slug) or len(args.slug) > 60:
        print("slug 只能用小写字母、数字和连字符，且不超过 60 字符（例如 labor-arbitration）。", file=sys.stderr)
        return 1

    target = ROOT / "skills" / args.slug
    if target.exists():
        print(f"已存在：{target}，未覆盖。", file=sys.stderr)
        return 1

    for sub in ("templates", "references", "scripts", "cases"):
        (target / sub).mkdir(parents=True, exist_ok=True)

    skill_md = target / "SKILL.md"
    skill_md.write_text(SKILL_TEMPLATE.format(slug=args.slug, title=args.title), encoding="utf-8")

    (target / "templates" / "case.template.json").write_text(
        json.dumps(CASE_TEMPLATE, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    (target / "references" / "checklist.md").write_text(
        "# 交付前检查\n\n- [ ] 无残留 {{占位符}}\n- [ ] 当事人信息、日期、金额、管辖法院核对\n"
        "- [ ] 引用的法律依据核对\n- [ ] 客户案件仅保存在 cases/ 本机目录或获授权的私密业务库；入库模板已完成隐私处理\n- [ ] 已提示律师复核\n",
        encoding="utf-8",
    )
    (target / "catalog.json").write_text(
        json.dumps(CATALOG_TEMPLATE, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )

    print(f"已创建 skill：{target}")
    try:
        page = build_page(ROOT)
        print(
            f"已同步《技能手册》：现在共 {page.skill_count} 个工作流 "
            f"（快照 {page.snapshot}）。"
        )
    except CatalogError as exc:
        print(f"! skill 已创建，但《技能手册》未能同步：{exc}", file=sys.stderr)
        return 1
    print(
        "下一步：补全 SKILL.md、catalog.json 和 references，"
        "再运行 python tools/setup.py 与 python tools/lint.py。"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
