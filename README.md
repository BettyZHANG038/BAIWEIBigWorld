# BAIWEIBigWorld

张律个人使用的 **AI-native 律师工作流仓库**。

一句话：**一个文件夹 = 一类法律工作 = 一个 skill**；`SKILL.md` 是流程，`templates/` 是模板；客户案情保存在该文件夹下被 `.gitignore` 保护的 `cases/` 或你控制的私密业务库中。**除按规则完成隐私处理的模板外，客户信息不上库。**

## 给律师：只需要记住三件事

1. **拿到新电脑**：双击仓库根目录的 `setup.command`（Mac）或 `setup.cmd`（Windows），看到“配置完成”就关掉窗口。
2. **开始干活**：打开你的 AI 工具（DSH / Claude Code / Codex / Gemini CLI / Cursor），直接说你要办的事，例如
   > 用 `divorce-litigation` skill，把这份离婚案件的要素起诉状和代理词做出来：……（发当事人信息）
3. **想保存版本**：对 AI 说
   > 提交一下。

   它会用 `git-commit` skill 自动排除客户资料、跑检查、写中文提交说明，并在**本机**保存一个 Git 版本。你不需要懂 Git、Python、命令行；出问题把窗口截图发给 AI。

> `git-commit` 默认只做本地提交，**不会上传 GitHub**。要上传，明确对 AI 说“push / 上传到 GitHub”。

## 给 AI 助手

**先读 [AGENTS.md](AGENTS.md)**。它是唯一全局规则真源，包含隐私红线、skill 路由、生成流程和提交约定。读完规则后，再读当前任务对应 `skills/<slug>/SKILL.md`。

## 新电脑初始化

- **Mac**：双击 `setup.command`
- **Windows**：双击 `setup.cmd`
- 命令行等价：`./setup.sh`（macOS/Linux）、`python tools/setup.py`

`tools/setup.py` 做五件事（脚本本身只用 Python 标准库）：

1. 在每个 AI 工具目录里为每个 skill 建**独立链接**（`.agents/skills/<slug>`、`.claude/skills/<slug>`、`.gemini/skills/<slug>`、`.cursor/skills/<slug>`，以及 `~/.agents`、`~/.claude`、`~/.gemini`、`~/.dsh`、`~/.cursor` 对应用户目录）——不是复制，也不会覆盖别的 skill；
2. 创建各 skill 的本地 `cases/` 目录；
3. 从 `config/profile.example.json` 生成 `config/profile.json`（本机、已忽略），首次请填律师姓名、律所、电话、地址；
4. 检查 `python-docx`，缺失时安装到本地 `tools/_vendor/`（已忽略，不污染系统 Python）；
5. 启用 `.githooks/pre-commit` 隐私钩子。

检查是否配好：

```bash
python tools/setup.py --check
python tools/lint.py
```

## 目录

```text
AGENTS.md                 唯一全局规则（AI 必须先读）
CLAUDE.md / GEMINI.md / .agents.md 等   只指向 AGENTS.md 的薄适配层
skills/<slug>/            一类法律工作
  SKILL.md                这个 skill 的唯一流程（AI 识别入口）
  templates/              唯一模板（直接身份字段已隐私处理，可保留其余案情）
  references/             法条、写作框架、交付检查
  scripts/                这个 skill 的生成脚本
  cases/                  客户案件本机工作副本（gitignored）
    <case-id>/
      case.json          本案事实的唯一真源
      source/            可选：原始材料
      output/            生成的文书
config/profile.json       本机律师配置（gitignored）
tools/                    setup / new_case / docx 填充 / lint / 隐私钩子 / git 工具
docs/                     架构说明、新增 skill 指南
```

## 已有 skill

| skill | 用途 |
|---|---|
| [divorce-litigation](skills/divorce-litigation/SKILL.md) | 离婚诉讼（女方为原告）：要素式民事起诉状、代理词、证据清单；模板可保留案情，但直接身份信息已替换为占位符 |
| [git-commit](skills/git-commit/SKILL.md) | 安全提交：自动排除客户资料、运行自检与隐私钩子、生成中文提交说明、只做本地 commit（不自动 push） |

**第一个 business skill（divorce-litigation）** 的本机案件工作副本在 `skills/divorce-litigation/cases/` 下（被 Git 忽略）。模板在 `templates/`：其中 `complaint-element.docx` 已替换并参数化为新版要素式起诉状模板，身份、诉请、事实理由、诉请依据由 `case.json` 填写，“对纠纷解决方式的意愿”板块固定保留模板内容。

## 手动运行（AI 也会调用这些命令）

```bash
# 新建一个本地案件（会从 case.template.json 复制骨架）
python tools/new_case.py divorce-litigation 2026-12-04-王女士

# 生成（详细说明见该 skill 的 SKILL.md）
python skills/divorce-litigation/scripts/build_case.py \
  skills/divorce-litigation/cases/2026-12-04-王女士

# 安全提交（先预览，再正式提交）
python skills/git-commit/scripts/safe_commit.py -m "更新……" --dry-run
python skills/git-commit/scripts/safe_commit.py -m "更新……"
```

## 隐私（红线）

- **核心口径：除模板外，客户信息不上库。** 客户信息可保存在本机 `cases/` 或你明确授权、仅本人可用的伙伴云私密库；未经授权不得另传其他云盘、网盘、第三方网站或外部服务。
- `skills/*/cases/`、`config/profile.json` 以及 `templates/` 之外的所有 docx/pdf/xlsx 被 `.gitignore` 忽略。**不要 `git add -f`**。
- `templates/` 是唯一例外：以真实文书制作模板时，必须先把所有自然人姓名、身份证号码、地址、电话、出生日期等直接身份或联系信息替换为占位符或匿名值，并清理文档元数据；其余案情、诉请、金额、日期和版式可以保留。未处理的真实文书不得入库。
- 不要把客户信息写进 `SKILL.md`、`references/`、`docs/`、`README.md`、非模板文件或提交信息。
- `git-commit` 脚本和隐私钩子会自动检测并排除客户资料；发现被强行暂存的敏感文件时，会停下来提示，不提交。推送前仍须逐项核对模板脱敏情况。
- 规则全文见 [AGENTS.md](AGENTS.md)，架构见 [docs/architecture.md](docs/architecture.md)。
