---
name: case-research
description: >-
  案例研判（内部简称 skill4）：按当事人姓名或案件流水号到律所授权的伙伴云只读检索对应词条信息，
  按《案例研判模板》六段式（核心争议事实、案件特殊点、办案难点、核心策略、办案亮点、办案结果）
  生成一份约 200 字、可直接选中复制的 Word 案例研判，并校验字数、六段齐全与事实可溯源。适用于用户说"做案例研判"
  "案例词条复盘""给某某出一份 200 字研判""把这条词条写成研判"等请求；不用于诉讼文书起草
  （用 divorce-litigation）、不用于接案诊断（用 diagnosis-delivery）、不用于报结归档（用 case-closing）。
metadata:
  title: 案例研判（skill4）
  version: "0.1.0"
  language: zh-CN
  jurisdiction: 中国大陆
---

# 案例研判（skill4）· 六段式 200 字

> 先读仓库根 `AGENTS.md` 与 `references/partner-cloud.md`、`references/research-template.md`、
> `references/checklist.md`。
> **一个 skill、一份研判**：`案例研判.docx`（可复制的 Word），六个标签固定顺序；`case.json` 六段正文是唯一真源。

## 1. 交付物

| 产物 | 位置 | 说明 |
|---|---|---|
| `entry.json` / `词条信息.md` | `cases/<case-id>/` | 伙伴云词条字段快照（本机素材，非交付物） |
| `case.json` | `cases/<case-id>/` | 从 `templates/case.template.json` 复制，六段正文唯一真源 |
| `案例研判.docx` | `cases/<case-id>/output/` | 唯一交付物；六段各成一个普通文本段落，无图片/表格/文本框/文档保护，可整段选中复制粘贴到案例库或其他文书；标签微软雅黑加粗、正文宋体 12pt、行距 1.5；多当事人时用 `--label 称谓`，文件名带备注 |

一次任务涉及多名当事人时，生成命令须传 `--label 当事人称谓`，交付时也呈现带备注的文件名；单当事人保持原命名。**不再输出 Markdown 文件**，交付一律为可复制的 Word。

## 2. 先做什么：伙伴云检索（只读）

1. 从用户消息取线索：当事人姓名 + 至少一个区分项（案件流水号、合同号、分案日期、案由、承办律师）。
2. 用 `scripts/fetch_entry.py` 在「律所案件」表检索，读婚姻历程、客户需求、子女/财产、办案日志、案由、结案方式与结构化标签词条；详见 `references/partner-cloud.md`。
3. **同名或同一客户多条记录**：脚本列出候选并停止，须用 `--item-id` / `--case-no` 明确指定后再拉详情，绝不把 A 的词条写进 B 的研判。
4. 查不到或关键字段为空：明确说"伙伴云未检索到 / 待核实"，请用户补充或提供本地材料；不得编造日期、金额、结果。
5. `fetch_entry.py` 只调用 `hac table +read`，不写伙伴云；产物只落在 `cases/<case-id>/`。

## 3. 六段模板与字数

模板真源 `templates/案例研判模板.md`，六段含义与字段映射见 `references/research-template.md`：

| 段 | 一句话口径 |
|---|---|
| 核心争议事实 | 关系背景、我方主张、对方态度、争议焦点、关键时间线 |
| 案件特殊点 | 过错与特殊情形、特殊主体、特殊程序、敏感因素 |
| 办案难点 | 证据、法律、对方策略、事实认定四类实质障碍 |
| 核心策略 | 主攻方向、关键动作、战术切点、节奏把控 |
| 办案亮点 | 区别于常规办理的突出成果（比例、金额、周期等） |
| 办案结果 | 结案方式、争取到什么、量化成果、是否符合预期 |

正文合计约 200 字（±20），每段 30–45 字；只依据词条素材，不编造、不承诺结果、不写占位符，正文用「我方/女方/男方」等称谓脱敏。

## 4. 工作流

在 `skills/case-research/` 下执行：

```bash
# 1) 检索词条（命中多条会列候选，需 --item-id 指定）
python scripts/fetch_entry.py --name <当事人姓名> --case-dir cases/<YYYY-MM-DD-称谓> [--item-id <item_id>]
# 2) 读 词条信息.md，把六段正文填入 case.json 的六个键
# 3) 生成研判
python scripts/build_research.py cases/<case-id> [--label <称谓>] [--force]
# 4) 校验后交付
python scripts/verify_research.py cases/<case-id> [--label <称谓>]
```

`build_research.py` 从 `case.json` 渲染输出 Word，若已存在同名文件需 `--force` 覆盖；`verify_research.py` 只读检查六段标签、字数、占位符/臆测词、与 `case.json` 逐字一致、Word 是否纯文本可复制，以及研判中出现的年份与金额能否在 `entry.json` 素材中溯源。校验不通过须回到 `case.json` 改内容后重新生成，不要直接改输出文件。

## 5. 隐私边界

- 客户信息只写入本机 `cases/<case-id>/` 或用户授权、仅本人可用的伙伴云；除按规定脱敏的模板外不得写入 `SKILL.md`、`references/`、代码注释、提交信息或其他会被 Git 跟踪的文件。
- `entry.json` 的 `_来源` 只记表、item_id、检索时间与关键词；账号、密码、token 不入库、不写进对话。
- 不把伙伴云原始客户材料上传到外部搜索、在线 OCR/翻译、网盘、邮件或第三方 API。
- 生成文件一律落在 `cases/<case-id>/output/`；`cases/` 已被 `.gitignore` 忽略，禁止 `git add -f`。
- 交付时提示律师复核结案方式、日期、金额与事实认定措辞。

## 6. 文件索引

| 文件 | 用途 |
|---|---|
| `templates/案例研判模板.md` | 六段式模板唯一真源（标签、顺序、各段含义） |
| `templates/case.template.json` | `case.json` 骨架 |
| `references/partner-cloud.md` | 伙伴云表/字段、检索顺序、CLI 代理问题、隐私边界 |
| `references/research-template.md` | 六段→字段映射与写作口径 |
| `references/checklist.md` | 交付前检查 |
| `scripts/fetch_entry.py` | 只读检索词条 → `entry.json` / `词条信息.md` / `case.json` 骨架 |
| `scripts/build_research.py` | `case.json` → `output/案例研判.docx`（纯文本段落、可复制） |
| `scripts/verify_research.py` | 六段、字数、占位符、事实溯源、Word 可复制性与 SSOT 一致性只读校验 |
