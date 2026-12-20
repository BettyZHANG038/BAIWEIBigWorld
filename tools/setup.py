#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""BAIWEIBigWorld：一条命令配置本机 AI 工具环境（无第三方依赖）。

做六件事：
1. 在仓库内和用户目录建立 skill 链接（链接，不复制）；
2. 为每个 skill 创建本地 cases/ 目录（已被 .gitignore 忽略）；
3. 若 config/profile.json 不存在，从 example 复制空白配置；
4. 检查/安装 python-docx 到 tools/_vendor；
5. 把各 skill 的白话介绍汇编到根目录《技能手册.html》；
6. 尝试启用 .githooks/pre-commit 隐私钩子。

用法：
    python tools/setup.py                 # 配置
    python tools/setup.py --check         # 只检查
    python tools/setup.py --dry-run       # 只显示要做什么
    python tools/setup.py --no-global     # 不改用户目录，只配仓库内链接
"""

from __future__ import annotations

import argparse
import importlib.util
import os
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
from build_skills_page import CatalogError, build_page, verify_page  # noqa: E402
from gitutil import find_git, run_git  # noqa: E402

SKILLS_DIR = ROOT / "skills"
PROFILE = ROOT / "config" / "profile.json"
PROFILE_EXAMPLE = ROOT / "config" / "profile.example.json"

# 仓库内：每个工具自己的 skills 目录；里面为每个 skill 建一条链接。
# 不把整个 skills 目录做成一个软链，避免和团队成员已有的其它 skill 冲突。
REPO_ROOTS = [
    ROOT / ".agents" / "skills",
    ROOT / ".claude" / "skills",
    ROOT / ".gemini" / "skills",
    ROOT / ".cursor" / "skills",
]

# 用户级：各工具会自动扫描的 skills 根目录
GLOBAL_ROOTS = [
    Path.home() / ".agents" / "skills",
    Path.home() / ".claude" / "skills",
    Path.home() / ".gemini" / "skills",
    Path.home() / ".dsh" / "skills",
    Path.home() / ".cursor" / "skills",
]


def discover_skills() -> list[Path]:
    if not SKILLS_DIR.is_dir():
        return []
    return sorted(p for p in SKILLS_DIR.iterdir() if p.is_dir() and (p / "SKILL.md").is_file())


def _is_link_like(path: Path) -> bool:
    return path.is_symlink() or (hasattr(os.path, "isjunction") and os.path.isjunction(path))


def _points_to(path: Path, target: Path) -> bool:
    try:
        return path.exists() and path.resolve() == target.resolve()
    except OSError:
        return False


def make_dir_link(link: Path, target: Path, *, relative: bool, dry: bool, force: bool) -> str:
    """创建目录链接；已指向 target 则跳过；不删除真实目录。

    返回状态：ok / created / conflict / error。
    """
    if _points_to(link, target):
        return "ok"

    if link.exists() or link.is_symlink():
        if _is_link_like(link) and force:
            if not dry:
                try:
                    if link.is_symlink():
                        link.unlink()
                    else:
                        os.rmdir(link)  # Windows junction
                except OSError as exc:
                    print(f"  ! 无法替换旧链接 {link}: {exc}")
                    return "error"
        else:
            print(f"  ! 已存在且不指向本仓库，未覆盖：{link}")
            if _is_link_like(link):
                try:
                    print(f"    当前指向：{link.resolve()}")
                except OSError:
                    pass
            return "conflict"

    if dry:
        print(f"  + 将创建链接：{link} -> {target}")
        return "created"

    link.parent.mkdir(parents=True, exist_ok=True)
    try:
        link_target = os.path.relpath(target, start=link.parent) if relative else str(target)
        try:
            link.symlink_to(link_target, target_is_directory=True)
        except OSError:
            # Windows：无 symlink 权限时退回 junction（不需要管理员权限）
            if os.name == "nt":
                result = subprocess.run(
                    ["cmd", "/c", "mklink", "/J", str(link), str(target)],
                    capture_output=True, text=True,
                )
                if result.returncode != 0:
                    print(f"  ! 创建 junction 失败：{link}\n    {result.stderr.strip()}")
                    return "error"
            else:
                raise
        print(f"  + 已创建链接：{link} -> {link_target}")
        return "created"
    except OSError as exc:
        print(f"  ! 创建链接失败：{link} ({exc})")
        return "error"


def ensure_docx_dependency(skip: bool) -> bool:
    """python-docx 是 build_case / lint 的依赖；缺失时自动装进 tools/_vendor（被忽略）。"""
    if importlib.util.find_spec("docx") is not None:
        print("  = 已安装 python-docx")
        return True
    vendor = ROOT / "tools" / "_vendor"
    if (vendor / "docx").is_dir():
        print(f"  = 已存在本地依赖：{vendor}（build_case.py 会自动加载）")
        return True
    if skip:
        print("  ! 未安装 python-docx；可用命令：python -m pip install -r requirements.txt")
        return False
    print("  + 未检测到 python-docx，尝试安装到 tools/_vendor（不修改系统 Python）…")
    try:
        result = subprocess.run(
            [sys.executable, "-m", "pip", "install", "--disable-pip-version-check",
             "--quiet", "--target", str(vendor), "-r", str(ROOT / "requirements.txt")],
            cwd=str(ROOT), capture_output=True, text=True, timeout=600,
        )
    except Exception as exc:  # noqa: BLE001
        print(f"  ! 自动安装失败：{exc}")
        print("    可稍后手动运行：python -m pip install -r requirements.txt")
        return False
    if result.returncode == 0:
        print(f"  + 已安装到 {vendor}（已在 .gitignore）")
        return True
    print("  ! 自动安装失败（可能需要网络或权限）。可稍后手动运行：python -m pip install -r requirements.txt")
    if result.stderr.strip():
        print("    " + result.stderr.strip().splitlines()[-1])
    return False


def enable_hooks() -> None:
    try:
        result = run_git(ROOT, "config", "core.hooksPath", ".githooks", timeout=30)
        if result.returncode == 0:
            print("  + 已启用隐私钩子：core.hooksPath = .githooks")
        else:
            print("  ! 未能启用隐私钩子（可稍后手动执行）：")
            print(f"    {result.stderr.strip() or result.stdout.strip()}")
    except Exception as exc:  # noqa: BLE001
        print(f"  ! 未能启用隐私钩子：{exc}")


def check_links(skills: list[Path], global_enabled: bool) -> bool:
    ok = True
    for root in REPO_ROOTS:
        if root.is_symlink() or not root.is_dir():
            print(f"  ✗ 仓库内 skill 目录缺失或仍是旧式整目录链接：{root}")
            ok = False
            continue
        for skill in skills:
            if not _points_to(root / skill.name, skill):
                print(f"  ✗ 仓库内链接缺失或错误：{root / skill.name}")
                ok = False
    if global_enabled:
        for root in GLOBAL_ROOTS:
            for skill in skills:
                link = root / skill.name
                if not _points_to(link, skill):
                    print(f"  ✗ 用户级链接缺失或错误：{link}")
                    ok = False
    if not PROFILE.is_file():
        print(f"  ! 尚未创建本机律师配置：{PROFILE}")
        print(f"    请复制 {PROFILE_EXAMPLE.name} 为 profile.json 后填写一次。")
    return ok


def main() -> int:
    parser = argparse.ArgumentParser(description="BAIWEIBigWorld 本机环境一键配置")
    parser.add_argument("--check", action="store_true", help="只检查，不修改")
    parser.add_argument("--dry-run", action="store_true", help="只显示计划，不修改")
    parser.add_argument("--no-global", action="store_true", help="不修改用户目录（~/.agents 等）")
    parser.add_argument("--force", action="store_true", help="替换指向别处的旧链接（不删真实目录）")
    parser.add_argument("--skip-hooks", action="store_true", help="不配置 Git 隐私钩子")
    parser.add_argument("--skip-deps", action="store_true", help="不自动安装 python-docx 依赖")
    args = parser.parse_args()

    skills = discover_skills()
    print(f"仓库：{ROOT}")
    print(f"发现 {len(skills)} 个 skill：{', '.join(s.name for s in skills) or '（无）'}")
    print(f"Python：{sys.version.split()[0]}")

    if args.check:
        ok = check_links(skills, not args.no_global)
        page_issues = verify_page(ROOT)
        for issue in page_issues:
            print(f"  ✗ {issue}")
        if not page_issues:
            print("  = 技能手册已是最新")
        ok = ok and not page_issues
        print("检查结果：" + ("通过" if ok else "存在缺失，请运行 python tools/setup.py"))
        return 0 if ok else 1

    dry = args.dry_run
    ok = True

    print("\n[1/6] 仓库内 skill 链接（每个工具目录下按 skill 独立链接）")
    for root in REPO_ROOTS:
        # 兼容上一版：如果 .claude/skills 等整个目录是指向本仓库 skills 的旧链接，
        # 自动迁移为真实目录 + 每个 skill 一条链接（不触碰别处的 skill）。
        if root.is_symlink() and _points_to(root, SKILLS_DIR):
            if dry:
                print(f"  + 将迁移旧式整目录链接为目录：{root}")
            else:
                root.unlink()
                root.mkdir(parents=True, exist_ok=True)
                print(f"  + 已迁移旧式链接为目录：{root}")
        if root.exists() and not root.is_dir():
            print(f"  ! 已存在但不是目录，未覆盖：{root}")
            ok = False
            continue
        if not root.exists() and not dry:
            root.mkdir(parents=True, exist_ok=True)
        for skill in skills:
            status = make_dir_link(root / skill.name, skill, relative=True,
                                   dry=dry, force=args.force)
            ok = ok and status in ("ok", "created")

    if not args.no_global:
        print("\n[2/6] 用户级 skill 链接")
        for root in GLOBAL_ROOTS:
            for skill in skills:
                status = make_dir_link(root / skill.name, skill, relative=False, dry=dry,
                                       force=args.force)
                ok = ok and status in ("ok", "created")

    print("\n[3/6] skill 的本地 cases/ 目录（gitignored）")
    for skill in skills:
        cases = skill / "cases"
        if cases.is_dir():
            print(f"  = 已存在：{cases}")
        elif dry:
            print(f"  + 将创建：{cases}")
        else:
            cases.mkdir(parents=True, exist_ok=True)
            print(f"  + 已创建：{cases}")

    print("\n[4/6] 本机律师配置")
    if PROFILE.is_file():
        print(f"  = 已存在：{PROFILE}")
    elif PROFILE_EXAMPLE.is_file():
        if dry:
            print(f"  + 将复制：{PROFILE_EXAMPLE.name} -> {PROFILE.name}")
        else:
            PROFILE.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(PROFILE_EXAMPLE, PROFILE)
            print(f"  + 已创建：{PROFILE}")
            print("    请填写一次律师姓名 / 律所 / 电话 / 地址（此文件不会提交）。")
    else:
        print(f"  ! 缺少示例配置：{PROFILE_EXAMPLE}")

    print("\n[5/6] python-docx（生成/检查 DOCX 的依赖）")
    deps_ok = True
    if dry:
        print("  · 配置时会检查并在缺失时安装到 tools/_vendor")
    else:
        deps_ok = ensure_docx_dependency(args.skip_deps)

    print("\n[6/6] 技能手册（根目录，可离线双击阅览）")
    if dry:
        print("  · 将按 skills/*/SKILL.md 与 catalog.json 重新汇编《技能手册.html》")
    else:
        try:
            page_result = build_page(ROOT)
            if page_result.changed:
                print(
                    f"  + 已同步：{page_result.output.name}，"
                    f"{page_result.skill_count} 个工作流（快照 {page_result.snapshot}）"
                )
            else:
                print(
                    f"  = 已是最新：{page_result.output.name}，"
                    f"{page_result.skill_count} 个工作流（快照 {page_result.snapshot}）"
                )
        except CatalogError as exc:
            print(f"  ! 技能手册未同步：{exc}")
            ok = False

    if not args.skip_hooks and not dry:
        print("\n[额外] Git 隐私钩子")
        enable_hooks()

    if dry:
        print("\n这是 --dry-run，没有改动任何文件。")
    elif ok and deps_ok:
        print("\n配置完成。验证：python tools/setup.py --check && python tools/lint.py")
    elif ok:
        print("\n链接配置完成，但 python-docx 依赖未就绪；请按上面的提示安装后再生成文书。")
    else:
        print("\n有部分配置或同步失败，请查看上面的提示；不会覆盖真实目录。")
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
