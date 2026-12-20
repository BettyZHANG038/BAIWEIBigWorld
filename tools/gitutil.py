#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""跨机器查找可用的 git，并统一执行 git 命令。

macOS 的 /usr/bin/git 可能因 Xcode 许可不可用；桌面工具（GitHub Desktop / DSH）
自带 git。这里按顺序找一个能实际运行的 git，避免让律师去处理开发环境问题。
"""

from __future__ import annotations

import os
import shutil
import subprocess
from functools import lru_cache
from pathlib import Path


def _candidate_paths():
    for env_name in ("BAIWEI_GIT", "GIT_BIN"):
        value = os.environ.get(env_name)
        if value:
            yield Path(value)
    found = shutil.which("git")
    if found:
        yield Path(found)
    # macOS GitHub Desktop
    yield Path("/Applications/GitHub Desktop.app/Contents/Resources/app/git/bin/git")
    # Windows GitHub Desktop（不同版本路径略有差异）
    local = os.environ.get("LOCALAPPDATA")
    if local:
        base = Path(local) / "GitHubDesktop"
        for pattern in ("app-*/resources/app/git/cmd/git.exe", "app-*/resources/app/git/bin/git.exe"):
            yield from base.glob(pattern)


@lru_cache(maxsize=1)
def find_git() -> str:
    for candidate in _candidate_paths():
        if not candidate.is_file():
            continue
        try:
            probe = subprocess.run([str(candidate), "--version"], capture_output=True,
                                   timeout=15)
        except Exception:  # noqa: BLE001
            continue
        if probe.returncode == 0:
            return str(candidate)
    return "git"  # 最后交给系统 PATH 兜底


def run_git(root, *args: str, text: bool = True, timeout: int = 120):
    """在 root 仓库执行 git，统一关闭中文路径转义。"""
    return subprocess.run(
        [find_git(), "-c", "core.quotePath=false", *args],
        cwd=str(root), capture_output=True, text=text, encoding="utf-8", errors="replace", timeout=timeout,
    )
