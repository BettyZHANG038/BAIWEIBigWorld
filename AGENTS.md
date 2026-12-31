# AGENTS.md — BAIWEIBigWorld 的唯一规则真源

本文件是这个仓库对所有 AI 编码 / 办公助手的最高层级规则。仓库里所有工具入口（`CLAUDE.md`、`GEMINI.md`、`.cursor/rules/`、`.github/copilot-instructions.md`，以及隐藏的 `.agents.md`）都只是指向本文件的薄适配层，**不得维护第二份规则**。

> 如果你是被其他工具通过 `CLAUDE.md`、`GEMINI.md` 等文件导入的：请以本文件为准。本文件与工具适配文件冲突时，以本文件为准。

---

## 0. 一句话理解这个仓库

这是张律的个人法律工作流仓库：

- **一个 `skills/<slug>/` 文件夹 = 一类法律工作 = 一个 skill**。
- 每个 skill 只有一份 `SKILL.md`（流程）和一份 `templates/`（模板），是该类工作的唯一真源（SSOT）。
- **除模板外，客户信息不上库。** 客户信息默认写入该 skill 的 `cases/<case-id>/`（被 `.gitignore` 忽略的本机工作副本），也可以保存在用户明确授权、仅本人可用的私密业务库中。
- 收到客户信息 → 找对应 skill → 建本机案件目录 → 把信息写进 `case.json` → 生成到 `cases/<case-id>/output/`。只有按第 1 节完成隐私处理的 `templates/` 文件可以入库。

---

## 1. 隐私红线（最高优先级，永不例外）

1. **除模板外，客户信息不上库。** 当事人姓名、电话、身份证号、住址、案号、案情、证据、金额、聊天记录等，只能保存在本机 `skills/<slug>/cases/**`，或用户明确授权、已设为仅本人可用的私密业务库（如伙伴云）中；不得写进 `SKILL.md`、`references/`、`docs/`、`README.md`、代码注释、提交信息或其他会被 Git 跟踪的非模板文件。
2. **模板是唯一例外，而且必须先做隐私处理。** 以真实文书制作 `templates/` 模板时，必须先把所有自然人姓名（当事人、子女、代理律师、收件人等）、身份证号码、地址、电话、出生日期等直接身份或联系信息替换为占位符或匿名值，并清理文档作者等元数据；其余案情、诉讼请求、事实与理由、金额、日期及版式可以保留。未做上述隐私处理的真实文书不得进入模板。
3. **禁止** `git add -f`、`git update-index --force-add` 或以任何方式强制加入被忽略的案件文件；禁止把案件文件改名为普通文档以绕过 `.gitignore`。
4. 客户资料可以按业务需要保存在你控制的私密业务库或本机 `cases/`；**未经用户明确授权，禁止**把客户资料上传到其他云盘、网盘、第三方网站、外部 API、外部 OCR/翻译服务或新的在线工具。用户主动发起的 AI 对话不属于本仓库的文件操作。
5. 生成的文件一律落在当前 skill 的 `cases/<case-id>/output/`。不要输出到仓库根目录、桌面、`docs/` 或别人能同步的目录。**一次任务涉及多个当事人时，输出文件名须在扩展名前加当事人备注**，格式为 `<原文件名>-<当事人称谓>.<ext>`（如 `01-案情分析与服务方案-杨女士.docx`、`02-婚姻诊断书-鄢女士.pptx`），向用户交付时也呈现带备注的文件名；生成脚本统一通过 `--label 杨女士` 实现（见 `tools/output_naming.py`），校验脚本可自动识别带备注文件。单当事人时保持原文件名。
6. `config/profile.json` 是本机律师配置，也不提交。只提交 `config/profile.example.json`。
7. 如果开始任务时发现非模板的客户资料已经被 Git 跟踪或出现在待提交区，或者模板仍含未处理的姓名、身份证号、地址等直接身份信息：**立即停止写入并向用户报告**，不要继续扩散，更不要顺手提交。
8. 提交前必须运行 `python tools/lint.py`，并确认 `git status --short` 里没有任何 `cases/`、`profile.json`、`output/` 或非模板的 docx/pdf。

> 这套规则保护的是 Git 仓库与其中可能被共享的模板，不是否定律师对客户资料的使用。判断标准只有一句：**除按规定完成隐私处理的模板外，客户信息不上库。**

---

## 2. 目录与 SSOT（唯一事实来源）

```text
.
├── AGENTS.md                 # 唯一全局规则真源
├── CLAUDE.md / GEMINI.md / .agents.md / .github/...  # 薄适配层，只指向 AGENTS.md
├── skills/
│   └── <slug>/               # 一类事 = 一个文件夹 = 一个 skill
│       ├── SKILL.md          # 该类工作的唯一流程真源（必需）
│       ├── catalog.json      # 给律师看的白话介绍（公开，随 skill 同步）
│       ├── templates/        # 该类工作的唯一模板目录（必需）
│       ├── references/       # 法条、检查清单、写作框架（按需读）
│       ├── scripts/          # 本 skill 可重复执行的脚本（可选）
│       └── cases/            # 客户案件本机工作副本（gitignored）
├── 技能手册.html             # 给律师看的可视化技能目录（自动生成，不手改）
├── config/
│   ├── profile.example.json  # 可提交的空白律师配置
│   └── profile.json          # 本机实际配置（gitignored）
├── tools/                    # 跨 skill 复用的基础设施
├── docs/                     # 架构、隐私、如何新增 skill
├── .githooks/pre-commit      # 隐私拦截钩子
└── .agents/skills 等         # setup 生成的链接，不是副本，不提交
```

### SSOT 的六条纪律

1. 规则只写在 `AGENTS.md`。其他工具文件只允许“请读 `AGENTS.md`”这一句话 + 必要导入语法。
2. 一类工作只写一个 `SKILL.md`。不要为 Claude、Codex、DSH 各写一份，也不要在 `README.md` 复述完整流程。
3. 模板只放 `skills/<slug>/templates/`。`cases/` 里生成的是**输出**，不要反向当模板用；需要改版式时改模板，再重生成。
4. `case.json` 是该案件事实的唯一真源。输出 docx 是派生产物：改事实 → 改 `case.json` → 重新生成，**不要只改输出文件**。
5. 律师的姓名、律所、电话、地址只在 `config/profile.json`。不要复制进每个 case、模板或 SKILL。
6. 同一信息只在一处维护。发现重复规则 / 重复模板 / 两个版本的法条时，先合并到唯一位置，再引用它。

---

## 3. 工具如何统一识别

### 3.1 全局规则的入口

| 工具 | 读取的入口 | 实际内容 |
|---|---|---|
| Codex / DSH / Cursor / 通用 | `AGENTS.md` | 唯一真源 |
| Claude Code | `CLAUDE.md` | 导入并指向 `AGENTS.md` |
| Gemini CLI | `GEMINI.md` | 指向 `AGENTS.md` |
| GitHub Copilot | `.github/copilot-instructions.md` | 指向 `AGENTS.md` |
| Cursor | `.cursor/rules/000-baiwei.mdc` | `alwaysApply`，指向 `AGENTS.md` |
| 兼容 | `.agents.md` | 只指向 `AGENTS.md` |

### 3.2 skill 的统一目录（Agent Skills 规范）

每个 skill 是一个含 `SKILL.md` 的文件夹，`SKILL.md` 的 YAML frontmatter 必须有 `name` 和 `description`：

```yaml
---
name: lowercase-hyphen-slug   # 必须与文件夹名一致
description: 一类工作的触发条件；写清“什么时候用、什么时候不用”
---
```

规范来源：<https://agentskills.io>。目录名 = frontmatter 的 `name`。

`tools/setup.py` 会为每台机器生成**链接**（不是复制）：

- 仓库内：`.agents/skills/<slug>`、`.claude/skills/<slug>`、`.gemini/skills/<slug>`、`.cursor/skills/<slug>` 分别链接到 `skills/<slug>`；
- 用户级：`~/.agents/skills/<slug>`、`~/.claude/skills/<slug>`、`~/.gemini/skills/<slug>`、`~/.dsh/skills/<slug>`、`~/.cursor/skills/<slug>` → 本仓库对应的 `skills/<slug>`

因此：

- 不要手工复制 skill 到 `.claude/skills` 等目录；那会破坏 SSOT。
- 不要提交这些链接。它们由 `python tools/setup.py` 在本机生成；仓库克隆后先运行一次。
- 每个工具目录里是**按 skill 一条条链接**（不是把整个 skills 目录做成一个大链接），所以团队成员的 `.claude/skills` 里已经有别的 skill 也不会被覆盖。
- 新增/改名 skill 后，重新运行 `python tools/setup.py`，让链接同步。

---

## 4. 新机器初始化（律师不用打开终端）

- **macOS**：在 Finder 里双击根目录的 `setup.command`。
- **Windows**：双击根目录的 `setup.cmd`。
- 命令行等价：`./setup.sh`（macOS/Linux）或 `python tools/setup.py`。

双击后看到“配置完成”即可关闭窗口；若失败，把窗口截图发给 AI，让 AI 处理——**不要让律师自己排查 Python/Git**。

`setup.py` 只依赖 Python 3 标准库，会做六件事：

1. 为各工具入口建立/刷新**按 skill 的独立链接**（仓库内 + 用户级；不会覆盖别的 skill 或真实目录）。
2. 创建各 skill 的 `cases/` 目录（已被 Git 忽略）。
3. 若 `config/profile.json` 不存在，从 `config/profile.example.json` 复制一份空白配置，提醒你填写一次。
4. 检查 `python-docx`；缺失时自动安装到 `tools/_vendor`（已忽略，不改系统 Python）。可用 `--skip-deps` 关闭。
5. 将各 skill 的白话介绍汇编为根目录 `技能手册.html`，让律师可离线直接打开。
6. 尝试启用 `.githooks/pre-commit` 隐私钩子（Git 不可用时只警告，不阻断）。

检查是否配好：

```bash
python tools/setup.py --check
python tools/lint.py
```

> Python：`setup.sh` / `setup.cmd` 会自动在系统 Python、DSH 内置 Python 中寻找可用者；如仍找不到，AI 负责指导安装，不要把技术细节丢给律师。

---

## 5. 接到一个法律工作任务时（必须按顺序执行）

### 第 1 步：找 skill（不要凭感觉直接写文书）

1. 扫描 `skills/*/SKILL.md` 的 frontmatter `description`，按“这一类事”匹配。
2. 找到就**完整阅读**该 `SKILL.md`，再读它明确要求读的 `references/`。
3. 若同时匹配多个或一个都匹配不上：先向用户确认；不要自创一个根目录散装文书。
4. 用户说“继续上次那个案件 / 改一下那个” → 先在 `skills/<slug>/cases/` 中找已有案件目录，读取它的 `case.json`，不要新建重复案件。

### 第 2 步：建本地案件目录（不要直接在 SKILL 文件夹乱放）

```bash
python tools/new_case.py <slug> <case-id>
```

- `case-id` 建议：`YYYY-MM-DD-客户代号`，例如 `2026-12-04-王女士`。
- 目录结构固定为：
  ```text
  skills/<slug>/cases/<case-id>/
  ├── case.json        # 案件事实的唯一真源（从模板复制后填写）
  └── output/          # 生成的文书，仅本地
  ```
- 已存在的案件目录不得覆盖；要改就改里面已有的 `case.json` / 重跑。
- 也可以用 `--from` 把用户提供的原始文件复制到 `cases/<case-id>/source/`（同样是本地的）。

### 第 3 步：把客户信息写进 `case.json`（不要写进非模板入库文件）

- 按该 skill 的 `references/field-guide.md` 映射字段。`case.json` 是本机案件文件，不入库。
- 不知道的事实写 `【待核实】`，**禁止编造**姓名、日期、金额、学历、职业、过错情节或法条。
- 一次只问最关键的缺失信息，尽量合并成一个问题；能从上下文确认的不要重复问。
- 敏感信息（身份证号、电话等）只写 `case.json` / `config/profile.json`，或保存到用户授权的私密业务库；不要写进 `SKILL.md`、其他非模板文件或提交信息。
- 用户后来又补充事实 → 只更新 `case.json`，再重新生成；不要维护两份事实。

### 第 4 步：用 skill 指定的命令生成

每个 skill 的 `SKILL.md` 有固定命令。不要手工复制模板到 output，也不要把未替换的模板当成品。

### 第 5 步：自检后再交付

- 全文没有残留 `{{...}}` 占位符、没有残留 `【待核实】`（除非用户明确同意保留待核实项）。
- 核对：当事人姓名 / 性别 / 身份证 / 住址、日期、金额、案由、管辖法院、案号、代理权限、落款。
- 核对：引用的法条、司法解释名称与条款数字；不要把“参考示例”当现行法。
- 核对：生成的路径在 `cases/.../output/`，没有出现在 `git status` 的待提交区。
- 明确告诉用户：**本文件由 AI 辅助起草，需律师审阅后提交法院**；说明你做的假设和仍需补充的事实。

### 第 6 步：交付

- 在回复里给本地路径（必要时说明是 `cases/` 下、不会提交）。
- 总结：已生成哪些文件、填了哪些待核实字段、有哪些风险点（如管辖、举证、诉讼时效、请求变更）。
- 除按第 1 节要求完成隐私处理并制作模板外，不要把客户原文或整份文书再贴进其他入库文件或提交信息。
- 若用户说“提交 / 保存一个版本”，转用 `git-commit` skill；不要自己直接 commit。

---

## 6. 新增 / 修改一个 skill

```bash
python tools/new_skill.py <slug> "<中文名>"
```

然后：

1. 写 `skills/<slug>/SKILL.md`：触发条件（description）、适用/不适用、输入、步骤、输出、隐私边界。
2. 模板放 `templates/`。可基于真实文书制作，但入库前必须把所有自然人姓名、身份证号码、地址、电话、出生日期等直接身份或联系信息替换为占位符或匿名值，并清理文档元数据；其余内容可以保留。**未做隐私处理的真实文书绝不能直接入库。**
3. 法条、检查清单、写作框架放 `references/`；按需引用，不要塞进 SKILL.md 让上下文爆炸。
4. 若需要生成脚本：放 `scripts/`；通用逻辑放 `tools/`，不要复制三份。
5. 新增 `templates/case.template.json` 或类似输入骨架 + `references/field-guide.md`。
6. 写 `skills/<slug>/catalog.json`（`new_skill.py` 已自动建骨架）：给律师看的白话介绍，说明什么时候用、可以怎么说、会得到什么、步骤、使用边界和隐私。它是公开的展示源，不替代 `SKILL.md`，不得写客户事实或真实个人信息。
7. 同步阅览入口：`python tools/setup.py` 会建立链接并重生成根目录 `技能手册.html`；也可单独运行 `python tools/build_skills_page.py`。**新增 skill，或修改任何 skill 的 `SKILL.md`、`catalog.json`、模板、脚本、references 后，都要重跑**；`new_skill.py` 创建骨架后已自动刷新一次。不要手改生成的 HTML。
8. 运行 `python tools/lint.py` 自检。它会检查 `catalog.json` 是否仍含「待填写」、`技能手册.html` 是否与各 skill 的公共文件同步；未同步时会要求重跑构建。

命名：文件夹与 frontmatter `name` 用 `lowercase-with-hyphens`；中文名放 `metadata.title`。不要用中文做目录名（部分工具的 skill name 只接受 ASCII）。

---

## 7. 提交 / 版本控制（律师不需要懂 Git）

- **用户说“提交 / commit / 保存一个版本 / 存档”时，先读 `skills/git-commit/SKILL.md`，用这个 skill 做，不要自己临时拼 git 命令。**
- `git-commit` skill 的脚本会自动：排除客户资料/本机配置 → 运行自检与隐私钩子 → 写提交说明 → 本地 commit → 用大白话汇报。
- 它只做**本地提交，不 push**；用户明确说“push / 上传到 GitHub”才 push。本仓库可能是公开的。
- 不要把客户资料 `git add -f`；不要 `--no-verify`；不要 `reset --hard`、`rebase`、`filter-branch` 或改写历史（除非用户明确要求并由 AI 另行谨慎处理）。
- 隐私钩子 `.githooks/pre-commit` 是最后一道闸门，不是让律师手动调试的工具；失败时由 AI 读懂并修复。
- 被忽略的案件目录不会出现在 `git status`，这是正常的。
- 提交信息不写客户姓名、案号、案情。
- 需要手工检查时：`git status --short` 只应有公开的规则、脚本、模板、文档。

---

## 8. 当前已有 skill

以 `skills/*/SKILL.md` 的 frontmatter 为准（本表只是索引，若不一致以各 SKILL.md 为准；新增 skill 后请同步本表）：

| slug | 用途 |
|---|---|
| `divorce-litigation` | 大陆离婚诉讼（女方为原告）：从伙伴云核对客户与案件信息，生成要素式起诉状、代理词、证据清单，以及按模板逻辑整理的庭前培训。 |
| `diagnosis-delivery` | 诊断交付：从伙伴云及本地材料生成《案情分析与服务方案》与《婚姻诊断书》PPT；仅重写指定分析板块，其余保留模板。 |
| `git-commit` | 安全本地 Git 提交：自动排除客户资料、运行自检/隐私钩子、生成中文提交说明，不自动 push。 |
| `case-closing` | 案件报结（内部简称 skill3）：从伙伴云核对信息，按诉讼类/非诉讼类自动选择归档清单和卷宗封面模板，一次生成案卷归档清单、办案小结、卷宗封面、报结考评表。 |
| `case-research` | 案例研判（内部简称 skill4）：从伙伴云只读检索当事人词条信息，按六段式模板生成约 200 字、可复制的 Word 案例研判，并校验字数、六段齐全、可复制性与事实可溯源。 |

给律师看的统一入口是根目录的 [技能手册](技能手册.html)（可离线双击打开），由各 skill 的 `catalog.json` 自动汇编。新增或修改 skill 后按第 6 节同步，不要只更新 README 的索引表。

---

## 9. 一句话检查清单

- [ ] 我读的是 `AGENTS.md` 与目标 `SKILL.md`，不是凭记忆写。
- [ ] 客户信息只写到 `skills/<slug>/cases/<case-id>/` 或用户授权的私密业务库；非模板入库文件没有客户事实，没有 `git add -f`。
- [ ] 新增或修改 skill 后已更新 `catalog.json`、重生成 `技能手册.html`，且 `tools/lint.py` 通过。
- [ ] 新建或更新的模板已去除姓名、身份证号、地址、电话、出生日期及文档元数据中的个人信息，其余案情是否获准保留已核对。
- [ ] 生成命令/字段来自 skill 文档，输出在 `output/`。
- [ ] 无残留占位符、无编造事实、无过期法条。
- [ ] 已提示律师复核，未擅自 push。
