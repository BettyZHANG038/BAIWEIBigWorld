#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把各 skill 的公开介绍汇编成给律师看的单文件《技能手册》。

内容来源：
- skills/<slug>/SKILL.md 的 metadata.title / metadata.version；
- skills/<slug>/catalog.json 的白话介绍；
- skills/<slug>/ 下的公共文件指纹（用来判断手册是否需要重新同步）。

输出：
- 仓库根目录的「技能手册.html」（样式和脚本全部内嵌，可离线双击打开）。

用法：
    python tools/build_skills_page.py
    python tools/build_skills_page.py --check

新增 skill 时，new_skill.py 会自动生成 catalog.json 骨架并同步本页；
以后修改任何 skill 的公共文件，都应重跑本脚本（setup.py 也会调用）。
"""

from __future__ import annotations

import argparse
import hashlib
import html
import json
import os
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parent.parent
ASSETS_DIR = Path(__file__).resolve().parent / "skills_page"
OUTPUT_NAME = "技能手册.html"
ACCENTS = {"clay", "gold", "jade"}


class CatalogError(ValueError):
    """catalog.json 或技能目录结构不符合要求。"""


@dataclass(frozen=True)
class BuildResult:
    changed: bool
    skill_count: int
    snapshot: str
    output: Path


def _esc(value: Any) -> str:
    return html.escape(str(value), quote=True)


def _plain_scalar(value: str) -> str:
    value = value.strip()
    if len(value) >= 2 and value[0] == value[-1] and value[0] in ("'", '"'):
        return value[1:-1]
    return value


def read_skill_frontmatter(text: str) -> dict[str, Any]:
    """读取 SKILL.md 的 frontmatter；不依赖 PyYAML。

    支持顶层的折叠/字面块，以及 metadata 下的一层简单键值。
    """
    lines = text.splitlines()
    if not lines or lines[0].strip() != "---":
        return {}
    try:
        end = lines.index("---", 1)
    except ValueError:
        return {}
    block = lines[1:end]
    data: dict[str, Any] = {}
    i = 0
    while i < len(block):
        raw = block[i]
        if not raw.strip() or raw[:1] in (" ", "\t", "#"):
            i += 1
            continue
        key, sep, rest = raw.partition(":")
        if not sep:
            i += 1
            continue
        key = key.strip()
        value = rest.strip()
        if key == "metadata":
            nested: dict[str, str] = {}
            i += 1
            while i < len(block):
                sub = block[i]
                if sub.strip() and not sub[:1].isspace():
                    break
                stripped = sub.strip()
                if stripped and not stripped.startswith("#") and ":" in stripped:
                    sub_key, _, sub_value = stripped.partition(":")
                    nested[sub_key.strip()] = _plain_scalar(sub_value)
                i += 1
            data[key] = nested
            continue
        if value in (">", ">-", "|", "|-"):
            folded = value.startswith(">")
            i += 1
            chunks: list[str] = []
            while i < len(block) and (block[i][:1].isspace() or not block[i].strip()):
                chunks.append(block[i].strip())
                i += 1
            cleaned = [chunk for chunk in chunks if chunk]
            data[key] = " ".join(cleaned) if folded else "\n".join(cleaned)
            continue
        data[key] = _plain_scalar(value)
        i += 1
    return data


def _nonempty_text(value: Any) -> bool:
    return isinstance(value, str) and bool(value.strip())


def validate_catalog(data: Any, where: str) -> list[str]:
    """检查给律师看的展示字段是否有正确的形状。"""
    if not isinstance(data, dict):
        return [f"{where}：顶层应为 JSON 对象"]

    issues: list[str] = []

    def require_text(key: str) -> None:
        if not _nonempty_text(data.get(key)):
            issues.append(f"缺少或为空的字段：{key}")

    if not isinstance(data.get("order"), int) or isinstance(data.get("order"), bool):
        issues.append("字段 order 应为整数")
    for key in ("category", "accent", "glyph", "opening", "tagline", "summary",
                "best_for", "privacy", "prompt"):
        require_text(key)
    if _nonempty_text(data.get("accent")) and data["accent"] not in ACCENTS:
        issues.append("accent 只能是 " + " / ".join(sorted(ACCENTS)))
    if _nonempty_text(data.get("glyph")) and len(data["glyph"].strip()) > 2:
        issues.append("glyph 请只用一个（最多两个）字")

    for key in ("phrases", "cautions"):
        value = data.get(key)
        if not isinstance(value, list) or not value:
            issues.append(f"字段 {key} 应为非空数组")
            continue
        for index, item in enumerate(value):
            if not _nonempty_text(item):
                issues.append(f"{key}[{index}] 应为非空文字")

    for key in ("outputs", "steps"):
        value = data.get(key)
        if not isinstance(value, list) or not value:
            issues.append(f"字段 {key} 应为非空数组")
            continue
        for index, item in enumerate(value):
            if not isinstance(item, dict):
                issues.append(f"{key}[{index}] 应为含 title / detail 的对象")
                continue
            for field in ("title", "detail"):
                if not _nonempty_text(item.get(field)):
                    issues.append(f"{key}[{index}] 缺少或为空的字段：{field}")
    return issues


def _skill_digest(skill_dir: Path) -> str:
    """对 skill 下所有公共文件计算稳定指纹，忽略本机案件与缓存。"""
    digest = hashlib.sha256()
    ignored_parts = {"cases", "__pycache__", ".pytest_cache"}
    ignored_names = {".DS_Store", "Thumbs.db"}
    files = sorted(
        p for p in skill_dir.rglob("*")
        if p.is_file()
        and not any(part in ignored_parts for part in p.relative_to(skill_dir).parts)
        and p.name not in ignored_names
        and p.suffix != ".pyc"
    )
    for file in files:
        relative = file.relative_to(skill_dir).as_posix()
        digest.update(relative.encode("utf-8"))
        digest.update(b"\0")
        digest.update(file.read_bytes())
        digest.update(b"\0")
    return digest.hexdigest()


def collect_skills(root: Path) -> list[dict[str, Any]]:
    """读取所有 skill 的白话介绍；缺文件或格式错误时抛出 CatalogError。"""
    skills_dir = root / "skills"
    skill_dirs = sorted(
        p for p in skills_dir.iterdir()
        if p.is_dir() and (p / "SKILL.md").is_file()
    ) if skills_dir.is_dir() else []
    if not skill_dirs:
        raise CatalogError("skills/ 下没有可展示的 skill")

    skills: list[dict[str, Any]] = []
    for skill_dir in skill_dirs:
        slug = skill_dir.name
        frontmatter = read_skill_frontmatter(
            (skill_dir / "SKILL.md").read_text(encoding="utf-8")
        )
        metadata = frontmatter.get("metadata")
        if not isinstance(metadata, dict):
            metadata = {}
        title = str(metadata.get("title") or slug).strip()
        version = str(metadata.get("version") or "").strip()

        catalog_path = skill_dir / "catalog.json"
        if not catalog_path.is_file():
            raise CatalogError(
                f"skills/{slug}/catalog.json 不存在；请补上给律师看的白话介绍"
            )
        try:
            catalog = json.loads(catalog_path.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            raise CatalogError(f"skills/{slug}/catalog.json 不是合法 JSON：{exc}") from exc
        issues = validate_catalog(catalog, f"skills/{slug}/catalog.json")
        if issues:
            raise CatalogError("；".join(issues))
        if not title:
            raise CatalogError(f"skills/{slug}/SKILL.md 缺少 metadata.title")

        data = dict(catalog)
        data.update({
            "slug": slug,
            "title": title,
            "version": version,
            "digest": _skill_digest(skill_dir),
        })
        skills.append(data)

    skills.sort(key=lambda item: (int(item["order"]), item["slug"]))
    return skills


def _snapshot(skills: list[dict[str, Any]]) -> str:
    digest = hashlib.sha256()
    for skill in skills:
        digest.update(skill["slug"].encode("utf-8"))
        digest.update(b"\0")
        digest.update(skill["digest"].encode("ascii"))
        digest.update(b"\n")
    return digest.hexdigest()[:8]


def _search_text(skill: dict[str, Any]) -> str:
    parts: list[str] = [
        skill["slug"],
        skill["title"],
        skill["category"],
        skill["opening"],
        skill["tagline"],
        skill["summary"],
        skill["best_for"],
        skill["privacy"],
        skill["prompt"],
        "工作流",
    ]
    parts.extend(skill["phrases"])
    parts.extend(skill["cautions"])
    for key in ("outputs", "steps"):
        for item in skill[key]:
            parts.extend((item["title"], item["detail"]))
    return " ".join(parts)


def _category_counts(skills: list[dict[str, Any]]) -> list[tuple[str, int]]:
    counts: dict[str, int] = {}
    for skill in skills:
        counts[skill["category"]] = counts.get(skill["category"], 0) + 1
    return list(counts.items())


def _render_hero_rows(skills: list[dict[str, Any]]) -> str:
    rows = []
    for index, skill in enumerate(skills, 1):
        rows.append(
            f'            <a class="directory-row" href="#skill-{_esc(skill["slug"])}" '
            f'data-accent="{_esc(skill["accent"])}">\n'
            f'              <span class="row-no">{index:02d}</span>\n'
            f'              <span class="row-copy">\n'
            f'                <span class="row-category">{_esc(skill["category"])}</span>\n'
            f'                <span class="row-title">{_esc(skill["title"])}</span>\n'
            f'              </span>\n'
            f'              <span class="row-arrow" aria-hidden="true">↗</span>\n'
            f'            </a>'
        )
    return "\n".join(rows)


def _render_prompt_cards(skills: list[dict[str, Any]]) -> str:
    cards = []
    for index, skill in enumerate(skills, 1):
        cards.append(
            f'          <button type="button" class="prompt-card" '
            f'data-open="{_esc(skill["slug"])}" data-accent="{_esc(skill["accent"])}" '
            f'aria-haspopup="dialog">\n'
            f'            <span class="prompt-topline">\n'
            f'              <span>{_esc(skill["category"])}</span>\n'
            f'              <span class="prompt-number">{index:02d}</span>\n'
            f'            </span>\n'
            f'            <span class="prompt-quote">“{_esc(skill["opening"])}”</span>\n'
            f'            <span class="prompt-foot">\n'
            f'              <span>对应工作流 · <strong>{_esc(skill["title"])}</strong></span>\n'
            f'              <span class="prompt-arrow" aria-hidden="true">→</span>\n'
            f'            </span>\n'
            f'          </button>'
        )
    return "\n".join(cards)


def _render_filter_buttons(skills: list[dict[str, Any]]) -> str:
    buttons = [
        f'              <button type="button" class="filter-button" data-filter="all" '
        f'aria-pressed="true">全部<span class="filter-count">{len(skills)}</span></button>'
    ]
    for category, count in _category_counts(skills):
        buttons.append(
            f'              <button type="button" class="filter-button" '
            f'data-filter="{_esc(category)}" aria-pressed="false">'
            f'{_esc(category)}<span class="filter-count">{count}</span></button>'
        )
    return "\n".join(buttons)


def _render_skill_cards(skills: list[dict[str, Any]]) -> str:
    cards = []
    for index, skill in enumerate(skills, 1):
        slug = _esc(skill["slug"])
        outputs = "\n".join(
            f'              <li>{_esc(item["title"])}</li>'
            for item in skill["outputs"]
        )
        version = (
            f'<span class="skill-version">v{_esc(skill["version"])}</span>'
            if skill["version"] else ""
        )
        cards.append(
            f'          <article class="skill-card" id="skill-{slug}" '
            f'data-skill="{slug}" data-category="{_esc(skill["category"])}" '
            f'data-accent="{_esc(skill["accent"])}" '
            f'data-search="{_esc(_search_text(skill))}">\n'
            f'            <span class="skill-watermark" aria-hidden="true">'
            f'{_esc(skill["glyph"])}</span>\n'
            f'            <div class="skill-topline">\n'
            f'              <div class="skill-ident">\n'
            f'                <span class="skill-no">{index:02d}</span>\n'
            f'                <span class="skill-category">{_esc(skill["category"])}</span>\n'
            f'              </div>\n'
            f'              <span class="skill-seal" aria-hidden="true">'
            f'{_esc(skill["glyph"])}</span>\n'
            f'            </div>\n'
            f'            <h3 class="skill-title">{_esc(skill["title"])}</h3>\n'
            f'            <p class="skill-tagline">{_esc(skill["tagline"])}</p>\n'
            f'            <p class="skill-summary">{_esc(skill["summary"])}</p>\n'
            f'            <div class="skill-outcomes">\n'
            f'              <span class="small-label">你会得到</span>\n'
            f'              <ul>\n{outputs}\n              </ul>\n'
            f'            </div>\n'
            f'            <div class="skill-phrase">\n'
            f'              <span class="small-label">你可以这样说</span>\n'
            f'              <p>“{_esc(skill["phrases"][0])}”</p>\n'
            f'            </div>\n'
            f'            <div class="skill-footer">\n'
            f'              <button type="button" class="skill-open" data-open="{slug}" '
            f'aria-haspopup="dialog" aria-label="查看{_esc(skill["title"])}的详情">'
            f'查看工作流 <span class="arrow" aria-hidden="true">↗</span></button>\n'
            f'              {version}\n'
            f'            </div>\n'
            f'          </article>'
        )
    return "\n".join(cards)


def _render_dialogs(skills: list[dict[str, Any]]) -> str:
    dialogs = []
    for skill in skills:
        slug = _esc(skill["slug"])
        title = _esc(skill["title"])

        phrases = "\n".join(
            f'                    <li><button type="button" class="phrase-button" '
            f'data-copy-text="{_esc(phrase)}" aria-label="复制说法：{_esc(phrase)}">'
            f'<span class="phrase-text">“{_esc(phrase)}”</span>'
            f'<span class="copy-state">复制</span></button></li>'
            for phrase in skill["phrases"]
        )
        timeline = "\n".join(
            f'                      <li><span class="step-no">{index:02d}</span>'
            f'<div><strong>{_esc(step["title"])}</strong>'
            f'<p>{_esc(step["detail"])}</p></div></li>'
            for index, step in enumerate(skill["steps"], 1)
        )
        cautions = "\n".join(
            f'                      <li>{_esc(caution)}</li>'
            for caution in skill["cautions"]
        )
        outcomes = "\n".join(
            f'                      <li><span class="outcome-no">{index:02d}</span>'
            f'<div><strong>{_esc(item["title"])}</strong>'
            f'<span class="outcome-note">{_esc(item["detail"])}</span></div></li>'
            for index, item in enumerate(skill["outputs"], 1)
        )
        version = (
            f"工作流版本 v{_esc(skill['version'])} · " if skill["version"] else ""
        )
        prompt = _esc(skill["prompt"])
        dialogs.append(
            f'  <dialog class="skill-dialog" id="detail-{slug}" data-skill="{slug}" '
            f'data-accent="{_esc(skill["accent"])}" aria-labelledby="detail-title-{slug}">\n'
            f'    <div class="detail-shell">\n'
            f'      <button type="button" class="detail-close" data-close '
            f'aria-label="关闭{title}的详情">\n'
            f'        <svg aria-hidden="true" viewBox="0 0 24 24"><path d="M6 6l12 12M18 6 6 18"/></svg>\n'
            f'      </button>\n'
            f'      <div class="detail-scroll">\n'
            f'        <header class="detail-header">\n'
            f'          <span class="detail-watermark" aria-hidden="true">{_esc(skill["glyph"])}</span>\n'
            f'          <div class="detail-topline">\n'
            f'            <span class="detail-category">{_esc(skill["category"])}</span>\n'
            f'            <code class="detail-code">{slug}</code>\n'
            f'          </div>\n'
            f'          <h2 id="detail-title-{slug}">{title}</h2>\n'
            f'          <p class="detail-tagline">{_esc(skill["tagline"])}</p>\n'
            f'          <p class="detail-summary">{_esc(skill["summary"])}</p>\n'
            f'        </header>\n'
            f'        <div class="detail-body">\n'
            f'          <div class="detail-main">\n'
            f'            <div class="use-when"><span>什么时候用</span>'
            f'<p>{_esc(skill["best_for"])}</p></div>\n'
            f'            <section class="detail-section" aria-label="可以怎么对 AI 说">\n'
            f'              <h3>你可以这样说<span class="section-hint">点一下，复制说法</span></h3>\n'
            f'              <ul class="phrase-list">\n{phrases}\n              </ul>\n'
            f'            </section>\n'
            f'            <section class="detail-section" aria-label="工作流步骤">\n'
            f'              <h3>它会怎么做</h3>\n'
            f'              <ol class="timeline">\n{timeline}\n              </ol>\n'
            f'            </section>\n'
            f'            <section class="detail-section" aria-label="使用边界">\n'
            f'              <h3>使用前请记住</h3>\n'
            f'              <ul class="caution-list">\n{cautions}\n              </ul>\n'
            f'            </section>\n'
            f'          </div>\n'
            f'          <aside class="detail-aside" aria-label="交付物与隐私说明">\n'
            f'            <div class="aside-card">\n'
            f'              <span class="aside-label">你会得到</span>\n'
            f'              <ol class="outcome-list">\n{outcomes}\n              </ol>\n'
            f'            </div>\n'
            f'            <div class="privacy-mini">\n'
            f'              <svg class="privacy-icon" aria-hidden="true" viewBox="0 0 24 24">'
            f'<path d="M12 3 5 6v5c0 4.4 2.7 8.1 7 10 4.3-1.9 7-5.6 7-10V6l-7-3Z"/>'
            f'<path d="m9 12 2 2 4-4"/></svg>\n'
            f'              <span class="aside-label">隐私与边界</span>\n'
            f'              <p>{_esc(skill["privacy"])}</p>\n'
            f'            </div>\n'
            f'            <div class="sentence-card">\n'
            f'              <span class="aside-label">直接这样对它说</span>\n'
            f'              <p class="sentence-text">“{prompt}”</p>\n'
            f'              <button type="button" class="copy-button" data-copy-text="{prompt}">\n'
            f'                <svg aria-hidden="true" viewBox="0 0 24 24">'
            f'<rect x="8" y="8" width="11" height="11" rx="1.5"/>'
            f'<path d="M16 8V6.5A1.5 1.5 0 0 0 14.5 5h-8A1.5 1.5 0 0 0 5 6.5v8'
            f'A1.5 1.5 0 0 0 6.5 16H8"/></svg>\n'
            f'                <span class="copy-label">复制整句</span>\n'
            f'              </button>\n'
            f'            </div>\n'
            f'            <a class="source-link" href="skills/{slug}/SKILL.md" '
            f'target="_blank" rel="noopener">查看完整工作流原文'
            f'<span aria-hidden="true">↗</span></a>\n'
            f'            <p class="aside-meta">{version}本页是白话说明，完整流程以原文为准。</p>\n'
            f'          </aside>\n'
            f'        </div>\n'
            f'      </div>\n'
            f'    </div>\n'
            f'  </dialog>'
        )
    return "\n\n".join(dialogs)


def render_page(skills: list[dict[str, Any]]) -> str:
    """渲染完整 HTML（CSS / JS 内嵌，无外部资源）。"""
    template = (ASSETS_DIR / "page.html").read_text(encoding="utf-8")
    css = (ASSETS_DIR / "page.css").read_text(encoding="utf-8").rstrip()
    js = (ASSETS_DIR / "page.js").read_text(encoding="utf-8").rstrip()
    snapshot = _snapshot(skills)
    replacements = {
        "%%CSS%%": css,
        "%%JS%%": js,
        "%%SKILL_COUNT_PAD%%": f"{len(skills):02d}",
        "%%SKILL_COUNT%%": str(len(skills)),
        "%%SNAPSHOT%%": snapshot,
        "%%HERO_ROWS%%": _render_hero_rows(skills),
        "%%PROMPT_CARDS%%": _render_prompt_cards(skills),
        "%%FILTER_BUTTONS%%": _render_filter_buttons(skills),
        "%%SKILL_CARDS%%": _render_skill_cards(skills),
        "%%DIALOGS%%": _render_dialogs(skills),
    }
    for token, value in replacements.items():
        template = template.replace(token, value)
    return template


def _placeholder_paths(value: Any, prefix: str = "") -> list[str]:
    found: list[str] = []
    if isinstance(value, dict):
        for key, child in value.items():
            path = f"{prefix}.{key}" if prefix else str(key)
            found.extend(_placeholder_paths(child, path))
    elif isinstance(value, list):
        for index, child in enumerate(value):
            found.extend(_placeholder_paths(child, f"{prefix}[{index}]"))
    elif isinstance(value, str) and "待填写" in value:
        found.append(prefix)
    return found


def verify_page(root: Path = ROOT) -> list[str]:
    """检查 catalog 质量与输出是否已同步；返回问题列表（只读）。"""
    try:
        skills = collect_skills(root)
    except CatalogError as exc:
        return [f"技能手册数据有误：{exc}"]

    issues: list[str] = []
    for skill in skills:
        paths = _placeholder_paths(skill, "catalog.json")
        if paths:
            issues.append(
                f"skills/{skill['slug']}/catalog.json 仍有待填写内容："
                + "、".join(paths[:5])
            )

    output = root / OUTPUT_NAME
    expected = render_page(skills)
    if not output.is_file():
        issues.append(f"缺少 {OUTPUT_NAME}；请运行 python tools/build_skills_page.py")
    else:
        actual = output.read_text(encoding="utf-8")
        if actual != expected:
            issues.append(
                f"{OUTPUT_NAME} 与当前 skill 不同步；"
                "请运行 python tools/build_skills_page.py（或 python tools/setup.py）"
            )
    return issues


def build_page(root: Path = ROOT) -> BuildResult:
    """生成 / 刷新技能手册；内容一致时不改写文件。"""
    skills = collect_skills(root)
    expected = render_page(skills)
    output = root / OUTPUT_NAME
    existing = output.read_text(encoding="utf-8") if output.is_file() else None
    changed = existing != expected
    if changed:
        temp = output.with_name(output.name + ".tmp")
        try:
            with open(temp, "w", encoding="utf-8", newline="\n") as handle:
                handle.write(expected)
            os.replace(temp, output)
        finally:
            if temp.exists():
                temp.unlink()
    return BuildResult(changed, len(skills), _snapshot(skills), output)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="生成律师可读的《技能手册》HTML")
    parser.add_argument("--check", action="store_true", help="只检查是否最新，不写入")
    parser.add_argument("--quiet", action="store_true", help="成功时不打印内容")
    args = parser.parse_args(argv)

    if args.check:
        issues = verify_page(ROOT)
        if issues:
            print("技能手册检查未通过：", file=sys.stderr)
            for issue in issues:
                print("  ✗ " + issue, file=sys.stderr)
            return 1
        if not args.quiet:
            print("技能手册已是最新。")
        return 0

    try:
        result = build_page(ROOT)
    except CatalogError as exc:
        print(f"无法生成技能手册：{exc}", file=sys.stderr)
        return 1

    if not args.quiet:
        if result.changed:
            print(
                f"已同步《技能手册》：{result.skill_count} 个工作流 → "
                f"{result.output.name}（快照 {result.snapshot}）"
            )
        else:
            print(
                f"《技能手册》已是最新：{result.skill_count} 个工作流"
                f"（快照 {result.snapshot}）"
            )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
