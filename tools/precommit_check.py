#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Git pre-commit 隐私闸门。

由 .githooks/pre-commit 调用。拦截至暂存区的非模板客户资料和本机密钥；
templates/ 是唯一例外，但入库前必须先完成姓名、身份证号、地址等隐私处理。
可用 --staged 显式传参（默认就是检查暂存区）。
"""

from __future__ import annotations

import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
from gitutil import run_git  # noqa: E402

FORBIDDEN_DIR_MARKERS = ("/cases/", "/output/", "/outputs/", "/clients/", "/inbox/", "/outbox/", "/local/")
FORBIDDEN_FILES = {"config/profile.json", ".env"}
SENSITIVE_SUFFIXES = (".docx", ".doc", ".pdf", ".pptx", ".ppt", ".xlsx", ".xls", ".csv")
SENSITIVE_NAME_WORDS = ("客户", "当事人", "案情", "笔录", "证据材料")

# 18 位中国身份证号（末位可为 X）；或 11 位手机号。模板中的直接身份字段须换成占位符或匿名值，正文字段仍不应出现真实身份证号或手机号。
ID_RE = re.compile(r"(?<![0-9A-Za-z])([1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[0-9Xx])(?![0-9A-Za-z])")
PHONE_RE = re.compile(r"(?<![0-9A-Za-z])1[3-9]\d{9}(?![0-9A-Za-z])")


def git(*args: str) -> subprocess.CompletedProcess:
    return run_git(ROOT, *args)


def staged_files() -> list[str]:
    result = git("diff", "--cached", "--name-only", "--diff-filter=ACMR")
    if result.returncode != 0:
        print("precommit: 无法读取暂存区，跳过检查：" + result.stderr.strip(), file=sys.stderr)
        return []
    return [line.strip() for line in result.stdout.splitlines() if line.strip()]


def check_path(name: str) -> str | None:
    low = name.lower()
    if low in FORBIDDEN_FILES or low.startswith(".env."):
        return "本机配置/密钥不应提交"
    for marker in FORBIDDEN_DIR_MARKERS:
        if marker in "/" + name:
            # 只拦截 skill 的 cases 或明确的本地私密目录；docs 等正常路径不含这些片段
            return f"客户资料目录（{marker.strip('/')}）不应提交"
    if name.startswith("skills/") and "/templates/" not in name and low.endswith(SENSITIVE_SUFFIXES):
        return "skill 中非 templates/ 的办公文件形似生成文书"
    if low.endswith(SENSITIVE_SUFFIXES) and "/templates/" not in name:
        return "非模板的办公文件不应提交"
    base = Path(name).name
    if any(word in base for word in SENSITIVE_NAME_WORDS):
        return "文件名含客户/案情/证据等敏感字样"
    return None


def check_content(name: str, content: str) -> str | None:
    if not name.lower().endswith((".md", ".txt", ".json", ".py", ".yml", ".yaml", ".csv", ".toml")):
        return None
    m = ID_RE.search(content)
    if m:
        return "内容中出现疑似 18 位身份证号"
    m = PHONE_RE.search(content)
    if m:
        return "内容中出现疑似 11 位手机号"
    return None


def main() -> int:
    files = staged_files()
    if not files:
        return 0

    problems: list[str] = []
    for name in files:
        reason = check_path(name)
        if reason:
            problems.append(f"{name} — {reason}")
            continue
        # 只对文本文件读暂存内容；docx/pdf 等二进制不解码
        if not name.lower().endswith((".md", ".txt", ".json", ".py", ".yml", ".yaml", ".csv", ".toml")):
            continue
        result = git("show", f":{name}")
        if result.returncode == 0:
            reason = check_content(name, result.stdout)
            if reason:
                problems.append(f"{name} — {reason}")

    if problems:
        print("\n提交被隐私钩子拒绝：暂存区疑似包含客户资料或本机密钥\n")
        for item in problems:
            print("  ✗ " + item)
        print("\n处理：git restore --staged <文件>，把案件资料移到 skills/<slug>/cases/（已忽略），")
        print("不要把客户资料改名为其他文件绕过。规则见 AGENTS.md 第 1 节。")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
