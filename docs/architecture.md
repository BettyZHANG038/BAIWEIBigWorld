# 架构：SSOT + 一类事一个 skill

## 1. 目标与非目标

**目标**

1. 不同 AI 工具（Codex、DSH、Claude Code、Gemini CLI、Cursor、Copilot）进入仓库后能读到同一套规则。
2. 一类法律工作只有一个 skill 文件夹；里面只有一份 `SKILL.md` 和一份 `templates/`。
3. 客户发来事实后，AI 可以用模板生成文书；客户资料保存在本机 `cases/` 或用户明确授权的私密业务库中，除完成隐私处理的模板外不上库。
4. 新电脑执行一条命令即可完成工具链接、目录、配置和隐私钩子的初始化。

**非目标（这一版不做）**

- 不自建案件管理 SaaS，不做多人协作，不默认把客户资料同步到云端；业务库只使用用户明确授权且设为仅本人可用的私密系统。
- 不自动判断法律关系或代替律师做诉讼策略；AI 生成的是初稿，必须律师复核。
- 不追求任意 DOCX 的完美无损填充；占位符填充以“模板由本仓库维护”为前提。

## 2. SSOT 表：每类信息只有一个主人

| 信息 | 唯一真源 | 派生 / 指向 |
|---|---|---|
| 全局 AI 规则 | `AGENTS.md` | `CLAUDE.md`、`GEMINI.md`、`.agents.md`、Cursor/Copilot 入口 |
| 一类工作的流程 | `skills/<slug>/SKILL.md` | 各工具通过链接读到同一文件；README 只做索引 |
| 给律师看的工作流白话说明 | `skills/<slug>/catalog.json` | 根目录 `技能手册.html`（由工具汇编，不手写 HTML） |
| 该类工作的模板 | `skills/<slug>/templates/` | `cases/<id>/output/` 里的生成文件 |
| 本案件的当事人事实 | `skills/<slug>/cases/<id>/case.json` | `output/` 中的 docx |
| 律师身份信息 | `config/profile.json`（本机、忽略） | 填入生成文书；不入库 |
| 工具存放 skill 的路径 | `tools/setup.py` 的常量 | 各机器的链接；不提交链接 |
| 隐私规则 | `.gitignore` + `AGENTS.md` 第 1 节 + `.githooks/pre-commit` | 文档复述不具约束力，以代码/规则为准 |

> 修改一个信息时，只改它的唯一真源；不要“顺手”改派生副本。

## 3. 为什么 canonical skills 放在 `skills/` 而不是 `.claude/skills/`

Agent Skills 的跨工具事实标准是：一个目录 = 一个 skill，目录里必须有 `SKILL.md`。

不同工具扫描的位置不同：

| 工具 | 仓库级 | 用户级 |
|---|---|---|
| Codex | `.agents/skills/` | `~/.agents/skills/` |
| DSH | `.agents/skills/` | `~/.dsh/skills/` |
| Claude Code | `.claude/skills/` | `~/.claude/skills/` |
| Gemini CLI | `.gemini/skills/`、也识别 `.agents/skills/` | `~/.gemini/skills/` |
| Cursor | `.agents/skills/`（及 `.cursor/skills/`） | `~/.cursor/skills/` |

如果把 `skills/` 放在某个工具的私有目录里，其余工具就要复制——复制就会分叉。

所以：

- 真源放中立的 `skills/`。
- `tools/setup.py` 在每台机器的工具目录（`.agents/skills/<slug>`、`.claude/skills/<slug>`、`.gemini/skills/<slug>`、`.cursor/skills/<slug>`，以及 5 个用户级目录）里**为每个 skill 建一条独立链接**，指向 `skills/<slug>`。不是把整个 `skills/` 做成一个大链接，所以不会和团队已有 skill 冲突。
- 链接生成物全部在 `.gitignore` 中；Git 不记录它们。
- 在 Windows 无 symlink 权限时，setup 自动用 `mklink /J` 目录 junction；仍不复制文件。

### 关于 `.agents.md`

常见公开约定是 `AGENTS.md`（无前导点）。但本仓库也保留 `.agents.md` 作为兼容入口，它只写“真源是 AGENTS.md”，不复制规则。

## 4. 一次任务的运行时流程

```text
用户消息（当事人信息）
   │
   ▼
AGENTS.md  (读规则 + 隐私红线)
   │  扫描 skills/*/SKILL.md 的 description
   ▼
skills/divorce-litigation/SKILL.md
   │  读 references/field-guide.md、checklist.md ...
   ▼
python tools/new_case.py divorce-litigation 2026-12-04-王女士
   │
   ├── skills/divorce-litigation/cases/2026-12-04-王女士/
   │      ├── case.json     ← 当事人事实唯一真源（从 case.template.json 复制）
   │      └── output/
   ▼
python skills/divorce-litigation/scripts/build_case.py <case-dir>
   │  合并 config/profile.json + case.json
   │  templates/*.docx  ──占位符填充──▶  output/*.docx
   ▼
tools/lint.py + 人工核对 → 交付本地路径
```

### 为什么用 `case.json` 而不是直接改 docx

- 事实（日期、金额、当事人、故事）是稳定数据；版式是可变的展示层。
- 下次补充事实或改模板，只需改 JSON / 模板再重生成，不用在一页页 Word 里找。
- 方便 lint、占位符校验和以后替换生成引擎。
- 文件在 `cases/` 中被 Git 忽略；本机工作副本和获授权的私密业务库是案件数据的使用范围，不入库。

## 5. 模板与填充机制

- 模板在 `templates/`，占位符用 `{{字段名}}`。
- `tools/docx_fill.py` 用 python-docx 替换正文、表格、页眉页脚中的占位符。
- 独立成段的占位符可展开多段落，支持少量写作标记：
  - `## 一级标题`（黑体）
  - `### 二级标题`（仿宋加粗）
  - `> 法条引文`（楷体、缩进）
  - `**整段加粗**`
- 模板中的 `{{占位符}}` 必须在 `templates/case.template.json` 里有对应键；`tools/lint.py` 会检查。
- 生成的 docx 是派生产物；如改内容，改 `case.json` 后重跑，不要只编辑输出。

### 模板的隐私处理

`skills/divorce-litigation/templates/complaint-element.docx` 已替换为以真实要素式起诉状为基础的新版本，只将直接身份/联系字段换成占位符，其余案情正文保留；另存 `complaint-element.generic.docx` 作为同版全参数化生成模板，由 `case.json` 填充，其中“对纠纷解决方式的意愿”板块固定。按“**除模板外，其余客户信息不上库**”的原则：

1. 模板是唯一例外，可以保留除直接身份信息外的案情、诉讼请求、事实与理由、金额、日期和版式；
2. 入库前必须把所有自然人姓名、身份证号码、地址、电话、出生日期等直接身份或联系信息替换为占位符或匿名值，并清理文档作者等元数据；
3. 未处理的真实文书不得进入仓库。模板可保留必要案情，但不得把示例内容当成其他当事人的事实；`complaint-element.docx` 保留的是经隐私处理的示例正文，自动生成使用独立的全参数化副本。

`argument.docx`、`evidence-list.docx` 和字段骨架仍是辅助模板，须与选用的事实形态和起诉状模板配套核对，不能机械混用。

## 6. 隐私的三层防线

| 层 | 机制 | 防什么 |
|---|---|---|
| 路径层 | 所有生成文件写入 `skills/*/cases/`；`.gitignore` 忽略 `cases/`、`output/`、`profile.json`、非模板 docx/pdf/表格 | 防 `git add .` 手滑 |
| 规则层 | `AGENTS.md` 第 1 节 + 各 `SKILL.md` 的隐私边界；除已隐私处理的模板外不上库，禁止 `git add -f`，禁止擅自外传 | 防 AI/人把事实写进非模板文件、未处理模板或提交信息 |
| 闸门层 | `.githooks/pre-commit` + `tools/precommit_check.py`：拦截案件目录、非模板办公文件、疑似 18 位身份证号和 11 位手机号 | 防绕过 `.gitignore` 的 `git add -f` |

注意：**AI 对话本身**是用户主动选择的服务。客户资料可以保存在用户控制的私密业务库或本机；上述防线只保证 Git 仓库中除完成隐私处理的模板外不出现客户信息。对会产生外部副作用的工具调用，仍遵守 AGENTS 的授权与最小必要规则。

## 7. 一条命令的幂等与安全

`tools/setup.py`：

- setup 本身只用 Python 标准库；
- 如缺 `python-docx`（填充/检查 DOCX 所需），自动安装到 `tools/_vendor`（已忽略）。可用 `--skip-deps` 关闭，安装失败只警告并给出手动命令；
- 已有正确链接 → 跳过；
- 工具目录里已有同名 skill 且指向别处 → 不删除、不覆盖，打印冲突（除非 `--force` 且确认只是旧链接）；已有无关目录照常共存；
- 上一版的“整目录链接”会自动迁移为真实目录 + 每个 skill 的独立链接；
- 仓库内用相对 symlink（仓库可移动/改名）；
- 用户级用绝对 symlink（工具按绝对路径扫描）；
- `--check` 只读检查；`--dry-run` 展示计划；`--no-global` 不动用户目录；`--skip-hooks` 不碰 git config；
- 写入 `core.hooksPath=.githooks` 之前若 Git 不可用只会警告；不会让初始化失败。

### 给律师看的《技能手册》

律师不必记 `diagnosis-delivery` 这类英文 slug，也不必翻目录：根目录的 `技能手册.html` 是可离线双击打开的单文件网页，支持按用途筛选、搜索、复制说法和查看每个工作流的使用边界。

- `skills/<slug>/catalog.json` 是给律师看的白话展示源，只放公开介绍，不写客户事实；流程仍以 `SKILL.md` 为唯一真源。
- `tools/build_skills_page.py` 读取 `SKILL.md` 的标题 / 版本、各 `catalog.json`，并计算每个 skill 公共文件（忽略 `cases/` 与缓存）的指纹，把 HTML、CSS、JS 全部内嵌输出为 `技能手册.html`。
- `tools/new_skill.py` 创建 `catalog.json` 骨架后立即刷新手册；`tools/setup.py` 每次会重生成；新增或修改任何 skill 后也可单独运行构建脚本。
- `tools/lint.py` 检查 `catalog.json` 是否仍有「待填写」，以及 `技能手册.html` 是否与当前 skill 同步；过期即报错，避免展示层悄悄落后。
- **不手改生成的 HTML**。改了 `catalog.json` 或任何 skill 公共文件，就重跑构建。

### 版本保存：也是 skill，不让律师碰 Git

律师说“提交一下”，AI 读 `skills/git-commit/SKILL.md`，调用 `skills/git-commit/scripts/safe_commit.py`：

- 自动把客户资料 / 本机配置 / 非模板办公文件识别出来，**排除在提交之外**（不是简单失败，不阻断公共改动的保存）；
- 运行 `tools/lint.py` 和隐私检查；钩子是最后闸门；
- 用 AI 写的中文提交说明做**本地 commit**，不 push；
- 如已跟踪非模板客户资料、模板含未处理身份信息或处于 merge/rebase 中间状态，则停下交 AI 处理；
- 不提供 `--no-verify`；不允许 `reset --hard`、`rebase`、`filter-branch` 等改写历史行为。

这样“不熟悉 Git”的律师只需要说一句话；排除敏感文件、写说明、出错恢复由 AI/skill 负责。隐私失败不会让人反复手动重试。

## 8. 扩展新的 skill

见 [add-a-skill.md](add-a-skill.md)。一句话：

1. `python tools/new_skill.py <slug> "<中文名>"`
2. 写 `SKILL.md`、`catalog.json`、模板、字段说明、检查清单
3. `python tools/setup.py` 刷新链接与《技能手册》
4. `python tools/lint.py` 通过 → 提交流程文档、白话介绍、经隐私处理的模板和生成的《技能手册》

## 9. 已知边界与后续路线

- **模板范围**：`divorce-litigation` 的 `complaint-element.docx` 为新版脱敏参照模板（保留示例正文），`complaint-element.generic.docx` 为生成器使用的全参数化副本，变量由 `case.json` 填充，“对纠纷解决方式的意愿”板块固定。`argument.docx`、`evidence-list.docx` 仍为辅助模板，须按新的案情与诉请核对证据和法律依据，不能机械套用旧默认。
- **AI 不是律师**：所有输出都要律师审阅；`tools/lint.py` 只做机器能检查的部分。
- **法条会变**：`references/legal-basis.md` 是写作时的核对清单，不是永久有效保证。
- **Windows**：脚本使用 `os.symlink`，无权限时自动降到 junction；本机未实机验证 Windows，首次使用请运行 `setup.py --check`。
- **Rendering**：默认只生成 DOCX（法院通常接受）；如需 PDF，请用本机 Office/WPS 导出，并核对字体（仿宋/楷体等）。
