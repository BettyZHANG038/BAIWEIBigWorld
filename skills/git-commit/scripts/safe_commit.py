#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""安全提交：让律师不用懂 Git，AI 也能可靠地把公共改动存成一个版本。

原则：
  - 除已完成隐私处理的模板外，客户资料/本机配置永不进入提交（检测到就自动排除，不阻断其他公共改动）。
  - 先跑仓库自检 + 隐私检查，再 commit；绝不使用 --no-verify。
  - 只做本地 commit，不 push；不重写历史；不覆盖别人的提交。
  - 出错时给律师能看懂的话。

用法（在仓库根或任何目录）：
    python skills/git-commit/scripts/safe_commit.py -m "提交说明"
    python skills/git-commit/scripts/safe_commit.py -m "..." --dry-run
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[3]
sys.path.insert(0, str(ROOT / "tools"))

from gitutil import find_git, run_git  # noqa: E402
import precommit_check  # noqa: E402


def git(*args: str):
    return run_git(ROOT, *args)


def changed_paths() -> list[str]:
    paths: set[str] = set()
    for args in (
        ("diff", "--name-only"),
        ("diff", "--cached", "--name-only"),
        ("ls-files", "--others", "--exclude-standard"),
    ):
        result = git(*args)
        if result.returncode == 0:
            paths.update(line.strip() for line in result.stdout.splitlines() if line.strip())
    return sorted(paths)


def tracked_paths() -> list[str]:
    head = git("rev-parse", "--verify", "HEAD")
    if head.returncode != 0:
        return []
    result = git("ls-tree", "-r", "--name-only", "HEAD")
    return [line.strip() for line in result.stdout.splitlines() if line.strip()]


def main() -> int:
    parser = argparse.ArgumentParser(description="安全地提交公共文件（不 push）")
    parser.add_argument("-m", "--message", required=True, help="提交说明（中文即可）")
    parser.add_argument("--dry-run", action="store_true", help="只预览，不改暂存区/不提交")
    args = parser.parse_args()
    message = args.message.strip()
    if not message:
        print("提交说明不能为空。", file=sys.stderr)
        return 2

    # 0. 仓库是否在合并/变基等中间状态——这种状态不要替律师做决定
    for state_file, label in (("MERGE_HEAD", "合并"), ("REBASE_HEAD", "变基"), ("CHERRY_PICK_HEAD", "cherry-pick")):
        if (ROOT / ".git" / state_file).exists():
            print(f"仓库正处于“{label}”中间状态，为避免丢改动，我没有自动提交。请把这句话发给 AI：先帮我处理未完成的{label}。")
            return 1

    # 1. 已经进入历史（HEAD）的客户资料：不要静默绕过，停止提交让 AI 清理
    bad_tracked = [p for p in tracked_paths() if precommit_check.check_path(p)]
    if bad_tracked:
        print("发现客户资料已经进入 Git 历史，这不是一次普通提交能修复的。我已停止提交：")
        for p in bad_tracked[:20]:
            print("  ✗ " + p)
        print("请把这句话发给 AI：帮我检查 Git 历史里的客户资料；非模板文件应留在本地 cases 或经授权的私密库，模板应先完成隐私处理。")
        return 2

    paths = changed_paths()
    if not paths:
        print("没有需要提交的改动。当前已经是最新版本。")
        return 0

    sensitive = sorted(p for p in paths if precommit_check.check_path(p))
    public = sorted(set(paths) - set(sensitive))

    print("将要提交（公共文件）：")
    for p in public:
        print("  · " + p)
    if sensitive:
        print("\n以下文件疑似客户资料/本机配置，已排除在提交之外；可继续按授权保存在本机 cases 或私密库：")
        for p in sensitive:
            print("  · " + p)

    if args.dry_run:
        print("\n--dry-run：只预览，没有改暂存区，也没有提交。")
        return 0

    if not public:
        print("\n没有可提交的公共文件；被排除的客户资料未动。")
        return 0

    # 2. 暂存全部，然后立即把敏感文件从暂存区移除（它们可能因未忽略而被 add 进来）
    result = git("add", "-A")
    if result.returncode != 0:
        print("暂存改动失败：\n" + (result.stderr or result.stdout))
        return 1
    if sensitive:
        result = git("restore", "--staged", "--", *sensitive)
        if result.returncode != 0:
            # 兼容旧 git：新文件从 index 移除
            git("rm", "--cached", "--quiet", "--", *sensitive)

    staged = [line.strip() for line in git("diff", "--cached", "--name-only").stdout.splitlines() if line.strip()]
    still_bad = [p for p in staged if precommit_check.check_path(p)]
    if still_bad:
        print("仍无法将以下文件移出暂存区，已停止：")
        for p in still_bad:
            print("  ✗ " + p)
        return 1
    if not staged:
        print("没有可提交的公共改动。")
        return 0

    # 3. 仓库自检
    print("\n运行仓库自检…")
    import subprocess
    lint = subprocess.run([sys.executable, str(ROOT / "tools" / "lint.py")],
                          cwd=str(ROOT), capture_output=True, text=True,
                          encoding="utf-8", errors="replace")
    if lint.returncode != 0:
        print("自检没有通过，我没有提交。请让 AI 修复下面的提示后再提交：\n")
        print((lint.stdout + lint.stderr).strip())
        return 1
    print("自检通过。")

    # 4. 提交前再用同一套隐私检查扫一遍暂存内容（钩子仍会再拦一次）
    guard = subprocess.run([sys.executable, str(ROOT / "tools" / "precommit_check.py")],
                           cwd=str(ROOT), capture_output=True, text=True,
                           encoding="utf-8", errors="replace")
    if guard.returncode != 0:
        print("隐私检查没有通过，我没有提交：\n")
        print((guard.stdout + guard.stderr).strip())
        return 1

    # 5. 本地 commit（不加 --no-verify，钩子照常运行）
    result = git("commit", "-m", message)
    if result.returncode != 0:
        print("提交没有完成：\n")
        print((result.stderr or result.stdout).strip())
        print("\n如果提示是 Git 身份未设置，请把截图发给 AI；不要自己猜邮箱。")
        return 1

    hash_result = git("rev-parse", "--short", "HEAD")
    short_hash = hash_result.stdout.strip() if hash_result.returncode == 0 else ""
    print("\n已在本机保存为一个 Git 版本（commit " + short_hash + "）。")
    print("提交说明：" + message)
    print("只做了本地提交，没有上传到 GitHub；需要上传请明确对 AI 说“push”。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
