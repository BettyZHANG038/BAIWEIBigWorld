# 新增一个 skill

## 1. 建骨架

```bash
python tools/new_skill.py <slug> "<中文名>"
```

- `slug`：小写字母/数字/连字符，例如 `labor-arbitration`、`contract-review`。
- 生成：`skills/<slug>/{SKILL.md,catalog.json,templates/,references/,scripts/,cases/}` 和一个最小 `templates/case.template.json`；同时自动刷新根目录 `技能手册.html`。

## 2. 必须写的五样东西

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

### (2) `templates/`：经隐私处理的模板

- 模板是“除模板外，客户信息不上库”的唯一例外。可以基于真实文书制作模板，但入库前必须先把所有自然人姓名（含当事人、子女、代理人、收件人）、身份证号码、地址、电话、出生日期等直接身份或联系信息替换为占位符或匿名值，并清理文档作者等元数据。
- 上述直接身份信息之外的案情、诉讼请求、事实与理由、金额、日期及版式可以保留；如果模板仍保留特定个案内容，必须在 `SKILL.md` 和字段说明中提醒使用者逐项核对，不能当作通用事实直接套用。
- 未做隐私处理的真实案件文书不得入库。占位符统一写成 `{{字段名}}`；模板中的占位符必须都在 `templates/case.template.json` 中有键，`tools/lint.py` 会校验。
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

### (5) `catalog.json`：给律师看的工作流介绍

`SKILL.md` 是给 AI 的流程真源；`catalog.json` 是给律师看的**白话展示源**，不替代流程。它决定《技能手册》里怎么介绍这项工作，也是每次同步都会被重读的公开文件。

`new_skill.py` 已生成骨架。写完 SKILL 后，把以下字段改成自然、准确的白话：

- `opening`：律师平常会怎么说这项工作，用在首页的对话示例；
- `tagline` / `summary`：一句话价值和两句说明；
- `best_for`：什么场景适合用；
- `outputs`：交付物名称与格式 / 要点；
- `phrases`：点一下就能复制的简短说法；
- `steps`：用律师看得懂的 3–4 步说明它会怎么做；
- `cautions`：适用范围、固定板块或必须由律师确认的边界；
- `privacy`：这项工作如何守住隐私红线；
- `prompt`：可直接复制给 AI 的完整说法；
- `category`（用于筛选）、`glyph`（一个字）、`accent`（`clay` / `gold` / `jade`）、`order`（排序，建议间隔 10）。

这里只写公开、稳定的说明，**不得写客户姓名、案情、金额等客户事实**。更多操作细节点开原文看 `SKILL.md`，不要两边各写一套流程。

## 3. 注册（不用手改注册表）

- `tools/setup.py` 自动扫描 `skills/*/SKILL.md`，重新运行即可把新 skill 链接到各工具。
- 同一个命令还会扫描每个 skill 的 `catalog.json`，重新生成根目录 `技能手册.html`；`new_skill.py` 创建骨架后已自动刷新一次。之后每次改动 `SKILL.md`、`catalog.json`、模板、脚本或 references，都要重跑 `python tools/setup.py`，或只刷新手册：`python tools/build_skills_page.py`。
- 不要手改 `技能手册.html`。它是派生产物，`tools/build_skills_page.py` 会把各 skill 的公共文件指纹写入页面；不同步时 `tools/lint.py` 会报错。`python tools/build_skills_page.py --check` 可只读检查。
- 不用复制到 `.claude/skills`：setup 的链接会覆盖。
- 只在 `AGENTS.md` 第 8 节的索引表加一行（该表是说明，不是逻辑来源）。

## 4. 验证

```bash
python tools/setup.py
python tools/setup.py --check
python tools/build_skills_page.py --check
python tools/lint.py
```

然后至少做一次“空案演练”：

```bash
python tools/new_case.py <slug> 2026-01-01-测试
# 填 case.json → 跑该 skill 的生成命令 → 检查 output/ 文件
```

测试案件也在 `cases/` 内，已被忽略；交付前可以删除（确认路径后再删）。

## 5. 提交前

- `git status --short` 只应有规则、代码、文档、`catalog.json`、`技能手册.html` 和已完成隐私处理的模板。
- 任何 `cases/`、`profile.json`、`output/` 都不应出现；隐私钩子会拦截。
- 不要把 `.agents/skills` 等生成的链接提交。
- 不要 push；除非张律明确要求。
