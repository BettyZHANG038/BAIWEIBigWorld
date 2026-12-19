# 新增一个 skill

## 1. 建骨架

```bash
python tools/new_skill.py <slug> "<中文名>"
```

- `slug`：小写字母/数字/连字符，例如 `labor-arbitration`、`contract-review`。
- 生成：`skills/<slug>/{SKILL.md,templates/,references/,scripts/,cases/}` 和一个最小 `templates/case.template.json`。

## 2. 必须写的四样东西

### (1) `SKILL.md` frontmatter

```yaml
---
name: labor-arbitration
description: >-
  【何时用】…
  【能产出】…
  【何时不用】…
metadata:
  title: 劳动仲裁
  version: "0.1.0"
---
```

- `description` 是 AI 触发此 skill 的唯一依据：写清“用户说什么、要做什么、产出什么”。
- 不要写客户姓名、案号、真实金额。
- `name` 必须与文件夹名一致。正文写法参照 `skills/divorce-litigation/SKILL.md`。

### (2) `templates/`：脱敏模板

- 只放空白模板，占位符写成 `{{字段名}}`。
- 不要把真实案件文书直接改个名字当模板。
- 模板中的占位符必须都在 `templates/case.template.json` 中有键，`tools/lint.py` 会校验。
- 版式说明（字体、字号、表格）写在模板本身或 `references/`，不要写在多份 README。

### (3) `references/`

建议至少：

- `field-guide.md`：每个 `{{字段名}}` 的含义、来源、写法示例、必填/可选。
- `checklist.md`：交付前核对（当事人、日期、金额、法条、管辖、隐私）。
- `legal-basis.md`：该领域要核对的法律依据（标注“以现行法为准”）。
- 可选的写作框架（如 `argument-framework.md`）。

### (4) 生成脚本（如需）

- 通用 DOCX 占位符填充已由 `tools/docx_fill.py` 提供。
- 具体 skill 的生成脚本放 `skills/<slug>/scripts/`，例如 `build_case.py`。
- 通用逻辑（文件、链接、检查、填充）放 `tools/`，不要复制到每个 skill。

## 3. 注册（不用手改注册表）

- `tools/setup.py` 自动扫描 `skills/*/SKILL.md`，重新运行即可把新 skill 链接到各工具。
- 不用复制到 `.claude/skills`：setup 的链接会覆盖。
- 只在 `AGENTS.md` 第 8 节的索引表加一行（该表是说明，不是逻辑来源）。

## 4. 验证

```bash
python tools/setup.py
python tools/setup.py --check
python tools/lint.py
```

然后至少做一次“空案演练”：

```bash
python tools/new_case.py <slug> 2026-01-01-测试
# 填 case.json → 跑该 skill 的生成命令 → 检查 output/ 文件
```

测试案件也在 `cases/` 内，已被忽略；交付前可以删除（确认路径后再删）。

## 5. 提交前

- `git status --short` 只应有公开的规则/模板/代码/文档。
- 任何 `cases/`、`profile.json`、`output/` 都不应出现；隐私钩子会拦截。
- 不要把 `.agents/skills` 等生成的链接提交。
- 不要 push；除非张律明确要求。
