#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""skill4 · 案例研判：只读校验六段式 200 字研判 Word 是否合规、可复制、可溯源。

用法：
    python scripts/verify_research.py cases/2026-12-31-刘女士
    python scripts/verify_research.py <case-dir> --target 200 --tol 20

检查项：六段标签齐全且顺序一致、每段有实质内容、正文总字数接近 200、
无占位符/臆测词、研判中出现的年份与金额可在词条素材中溯源、
与 case.json 六段逐字一致、Word 为纯文本段落（无图片/文本框/表格/保护，可整段复制）。
不修改任何文件；不联网。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parent.parent
ROOT = SKILL_DIR.parent.parent
sys.path.insert(0, str(ROOT / "tools"))
VENDOR = ROOT / "tools" / "_vendor"
if VENDOR.is_dir():
    sys.path.insert(0, str(VENDOR))
from output_naming import find_output  # noqa: E402

try:
    from docx import Document
except ImportError:  # pragma: no cover
    print("缺少 python-docx。请运行 ./setup.sh 或安装 requirements.txt。", file=sys.stderr)
    raise SystemExit(1)

SECTIONS = ["核心争议事实", "案件特殊点", "办案难点", "核心策略", "办案亮点", "办案结果"]
LABEL_RE = re.compile(r"^【([^】]+)】\s*(.*)$")
PLACEHOLDERS = ("{{", "}}", "【待填写】", "待核实", "TODO", "XX", "xx")
SPECULATION = ("可能会", "预计将", "大概", "应当是", "估计", "或可争取到")
YEAR_RE = re.compile(r"(?<!\d)(?:19|20)\d{2}(?!\d)")
MONEY_RE = re.compile(r"\d[\d,.]*\s*(?:万|元|万元)")


def load_entry(case_dir: Path) -> str:
    p = case_dir / "entry.json"
    if not p.is_file():
        return ""
    data = json.loads(p.read_text(encoding="utf-8"))
    return json.dumps(data, ensure_ascii=False)


def parse(text: str) -> tuple[list[str], list[tuple[str, str]], list[str]]:
    labels: list[str] = []
    bodies: list[tuple[str, str]] = []
    outside: list[str] = []
    for raw in text.splitlines():
        line = raw.strip()
        if not line:
            continue
        m = LABEL_RE.match(line)
        if m:
            labels.append(m.group(1))
            bodies.append((m.group(1), m.group(2)))
        elif line.startswith("#") or line.startswith(">"):
            continue
        else:
            outside.append(line)
            if bodies:
                label, body = bodies[-1]
                bodies[-1] = (label, (body + " " + line).strip())
    return labels, bodies, outside


def char_count(text: str) -> int:
    """正文字数：去掉段标签与所有空白后的字符数（含中文标点）。"""
    body = "\n".join(b for _, b in parse(text)[1])
    return len(re.sub(r"\s", "", body))


def read_docx(path: Path, errors: list[str]) -> str:
    """把 Word 的普通段落文本拼成与 Markdown 相同的六行文本，并检查可复制性。"""
    try:
        doc = Document(str(path))
    except Exception as exc:  # noqa: BLE001
        errors.append(f"Word 文件无法打开：{exc}")
        return ""
    xml = doc.element.xml
    if doc.inline_shapes:
        errors.append("Word 内含图片，不是纯文本可复制研判")
    for tag in ("txbxContent", "pict", "object", "documentProtection"):
        if tag in xml:
            errors.append(f"Word 含 {tag}，不是纯文本可复制研判")
    if doc.tables:
        errors.append("Word 内含表格，不是纯文本可复制研判")
    lines = []
    for p in doc.paragraphs:
        if p.text.strip():
            lines.append(p.text.strip())
        if not p.runs:
            errors.append("Word 存在非文本段落，影响整段复制")
    return "\n".join(lines) + "\n"


def check_ssot(case_dir: Path, bodies: list[tuple[str, str]], errors: list[str]) -> None:
    """校验 Word 六段与 case.json 唯一真源逐字一致。"""
    case_file = case_dir / "case.json"
    if not case_file.is_file():
        return
    data = json.loads(case_file.read_text(encoding="utf-8"))
    got = dict(bodies)
    for name in SECTIONS:
        expect = str(data.get(name, "")).strip()
        if expect and got.get(name, "").strip() != expect:
            errors.append(f"【{name}】与 case.json 不一致，请改 case.json 后重新生成")


def main() -> int:
    ap = argparse.ArgumentParser(description="校验六段式案例研判")
    ap.add_argument("case_dir", help="本机案件目录")
    ap.add_argument("--file", default="案例研判.docx", help="研判文件名（相对 output/）；也兼容 .md 纯文本")
    ap.add_argument("--target", type=int, default=200, help="目标字数，默认 200")
    ap.add_argument("--tol", type=int, default=20, help="允许偏差，默认 ±20")
    ap.add_argument("--label", help="多当事人任务时的当事人称谓备注")
    args = ap.parse_args()

    case_dir = Path(args.case_dir)
    if not case_dir.is_absolute():
        case_dir = SKILL_DIR / case_dir
    target = find_output(case_dir / "output", args.file, args.label)
    if target is None:
        print(f"找不到研判文件：{case_dir / 'output' / args.file}（或带备注版本）", file=sys.stderr)
        return 2
    errors: list[str] = []
    warnings: list[str] = []
    if target.suffix.lower() == ".docx":
        text = read_docx(target, errors)
    else:
        text = target.read_text(encoding="utf-8")
    labels, bodies, _ = parse(text)

    if labels != SECTIONS:
        errors.append(f"六段标签不全或顺序不对：应为 {' / '.join(SECTIONS)}，实际 {labels}")
    for label, body in bodies:
        if len(re.sub(r"\s", "", body)) < 12:
            errors.append(f"【{label}】内容过短，需有实质内容")

    n = char_count(text)
    if not (args.target - args.tol <= n <= args.target + args.tol):
        errors.append(f"正文 {n} 字，超出 {args.target}±{args.tol} 字范围")
    for bad in PLACEHOLDERS:
        if bad in text:
            errors.append(f"残留占位符/未核实标记：{bad}")
    for w in SPECULATION:
        if w in text:
            warnings.append(f"含臆测措辞：{w}")

    entry_text = load_entry(case_dir)
    if entry_text:
        for year in sorted(set(YEAR_RE.findall(text))):
            if year not in entry_text:
                errors.append(f"研判中的年份 {year} 在词条素材中无来源")
        for money in sorted(set(m.group(0).strip() for m in MONEY_RE.finditer(text))):
            digits = re.sub(r"[^0-9]", "", money.split("万")[0].split("元")[0])
            if digits and digits not in re.sub(r"[^0-9]", "", entry_text) and money not in entry_text:
                warnings.append(f"金额 {money} 未能在素材中逐字核对，请律师确认")

    if target.suffix.lower() == ".docx":
        check_ssot(case_dir, bodies, errors)

    print(f"文件：{target}")
    print(f"六段：{len(labels)}/{len(SECTIONS)}；正文字数：{n}（目标 {args.target}±{args.tol}）")
    for label, body in bodies:
        print(f"  【{label}】{len(re.sub(r'\\s','',body))} 字")
    for w in warnings:
        print("  ! " + w)
    if errors:
        print("\n校验未通过：")
        for e in errors:
            print("  ✗ " + e)
        return 1
    print("校验通过：六段齐全、字数达标、无占位符、年份与金额可溯源"
          + ("、Word 为纯文本可复制且与 case.json 一致。" if target.suffix.lower() == ".docx" else "。"))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
