#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""为一个 skill 新建本地案件目录（gitignored）。

用法：
    python tools/new_case.py divorce-litigation 2026-12-04-王女士
    python tools/new_case.py divorce-litigation 2026-12-04-王女士 --from ~/Desktop/材料.pdf

生成：
    skills/<slug>/cases/<case-id>/
      case.json        从该 skill 的 templates/case.template.json 复制
      output/          放生成文书
      source/          可选，--from 复制来的原始材料
"""

from __future__ import annotations

import argparse
import re
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CASE_ID_RE = re.compile(r"^[0-9A-Za-z\u4e00-\u9fff][0-9A-Za-z\u4e00-\u9fff._-]*$")


def main() -> int:
    parser = argparse.ArgumentParser(description="新建本地案件目录")
    parser.add_argument("slug", help="skill 文件夹名，例如 divorce-litigation")
    parser.add_argument("case_id", help="案件代号，例如 2026-12-04-王女士")
    parser.add_argument("--from", dest="sources", nargs="*", default=[],
                        help="可选：复制到 source/ 的原始材料路径")
    parser.add_argument("--force", action="store_true", help="仅允许在已有空目录内补建")
    args = parser.parse_args()

    skill = ROOT / "skills" / args.slug
    if not (skill / "SKILL.md").is_file():
        print(f"找不到 skill：{args.slug}（需要 {skill / 'SKILL.md'}）", file=sys.stderr)
        return 1
    if not CASE_ID_RE.match(args.case_id) or ".." in args.case_id:
        print("案件代号不合法：只能用中英文、数字、点、下划线、连字符，且不能包含路径。", file=sys.stderr)
        return 1

    case_dir = skill / "cases" / args.case_id
    if case_dir.exists() and any(case_dir.iterdir()) and not args.force:
        print(f"案件目录已存在且非空：{case_dir}\n要修改已存在的案件，请直接编辑其中的 case.json 并重跑生成命令。", file=sys.stderr)
        return 1

    (case_dir / "output").mkdir(parents=True, exist_ok=True)
    print(f"+ 案件目录：{case_dir}")

    template = skill / "templates" / "case.template.json"
    case_json = case_dir / "case.json"
    if not case_json.exists():
        if template.is_file():
            shutil.copyfile(template, case_json)
            print(f"+ 已复制事实骨架：{case_json}")
        else:
            print(f"! 该 skill 还没有 templates/case.template.json，请手工创建 case.json。")
    else:
        print(f"= 已有事实文件（未覆盖）：{case_json}")

    if args.sources:
        source_dir = case_dir / "source"
        source_dir.mkdir(parents=True, exist_ok=True)
        for src in args.sources:
            path = Path(src).expanduser().resolve()
            if not path.exists():
                print(f"! 找不到源文件，跳过：{src}")
                continue
            dest = source_dir / path.name
            if dest.exists():
                print(f"! source 中已有同名文件，跳过：{dest}")
                continue
            if path.is_dir():
                shutil.copytree(path, dest)
            else:
                shutil.copy2(path, dest)
            print(f"+ 已复制原始材料：{dest}")

    print("\n下一步：")
    print(f"  1. 填写：{case_json}")
    print("  2. 按该 skill 的 SKILL.md 生成到 output/")
    print("\n提醒：cases/ 已被 .gitignore 忽略，是客户案件的本机工作副本；除完成隐私处理的模板外，客户信息不上库，不要 git add -f。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
