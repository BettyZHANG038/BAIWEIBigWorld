---
name: case-closing
description: >-
  案件报结（内部简称 skill3）：先按委托人标识到律所授权的伙伴云检索并核对案件信息，再按 case.json 的
  “案件类别”自动判断诉讼类或非诉讼类，调用对应的案卷归档清单、卷宗封面模板，并同时生成办案小结和
  律所报结考评表，一次出齐四份电子文档。适用于用户说“案件报结”“报结材料”“做案子归档/归卷”
  “办案小结”“卷宗封面”“案卷归档清单”“报结考评表”等请求；不用于诉讼文书起草（用 divorce-litigation）、
  不用于接案诊断（用 diagnosis-delivery）。
metadata:
  title: 案件报结（skill3）
  version: "0.2.1"
  language: zh-CN
  jurisdiction: 中国大陆
---

# 案件报结（skill3）· 诉讼类 / 非诉讼类

> 先读仓库根 `AGENTS.md` 与 `references/partner-cloud.md`、`references/field-guide.md`、`references/writing-rules.md`、
> `references/checklist.md`。
> **一个 skill、一次生成四份文件**：`案卷归档清单`、`办案小结`、`卷宗封面`、`报结考评表`。不要把模板拆成四个 skill。

## 1. 交付物与分支

从同一份 `case.json` 在 `cases/<case-id>/output/` 生成四份；**脚本读 `案件类别` 自动选分支**。**一次任务涉及多名当事人时，生成命令须传 `--label 当事人称谓`（如 `--label 鄢女士`），输出文件名自动带该备注**（如 `02-办案小结-鄢女士.docx`），交付时也呈现带备注的文件名；单当事人时保持原命名。

| `案件类别` | 01 归档清单 | 02 | 03 卷宗封面 | 04 |
|---|---|---|---|---|
| `诉讼类` | `01-案卷归档清单（诉讼类）.docx` ← `templates/archive-list-litigation.docx` | `02-办案小结.docx` | `03-卷宗封面（诉讼类）.docx` ← `templates/file-cover-litigation.docx` | `04-律所报结考评表.docx` |
| `非诉讼类` | `01-案卷归档清单（非诉讼类）.docx` ← `templates/archive-list-nonlitigation.docx` | `02-办案小结.docx` | `03-卷宗封面（非诉讼类）.docx` ← `templates/file-cover-nonlitigation.docx` | `04-律所报结考评表.docx` |

`案卷归档清单2025.8` 原文件本来就含诉讼类、非诉讼类两张表：本 skill 已拆成两个模板。诉讼类用“诉讼类”表；非诉用第二张“非诉讼类”表 + `律师业务档案卷宗封面（非诉类）.docx`。**不要一张清单同时放两类案件、也不要把诉讼模板套给非诉。**

`办案小结`、`报结考评表` 不分诉讼/非诉，两种类别都会生成。当前仅这 4 份，不另外拆 skill。

**留白不由 AI 猜**：归档清单“有无”列；考评表评分、理由、整案评价、案件点评、考评人/核准人/考评时间；卷宗封面评查结果、评查人员、保管期限、备注；手写签名/日期。由律师或评查、行政人员填写。不替代律师做事实与法律判断。

## 2. 先做什么：伙伴云检索

用户说“给某某做案件报结/归档”时：

1. 从用户消息提取线索：委托人姓名 + 电话后四位/案号/案由/承办律师等至少一个区分项。
2. 在律所授权的伙伴云（客户/案件/合同记录）检索并核对：姓名、案由、对方、管辖法院、承办律师、收案日期、裁判或结案结果。
3. 同名、多条记录或信息不一致 → **先向用户确认**，绝不混用。
4. 读到的值按 `references/field-guide.md` 映射到 `case.json`。找不到就写 `【待核实】`，查不到不等于没有。
5. 用本地判决书/调解书/案卷材料交叉核对；冲突写出来让律师定。
6. **判断案件类别**：伙伴云/案卷上写“诉讼”“一审/二审”或存在法院裁判文书 → `诉讼类`；写明“非诉”“法律顾问/代书/协议/专项法律服务”、没有法院裁判文书 → `非诉讼类`。拿不准就问用户，不能默认。
7. 诉讼/非诉会改变要调的模板；在 `case.json` 的 `案件类别` 写清 `诉讼类` 或 `非诉讼类`，脚本自动切换。

详见 `references/partner-cloud.md`。伙伴云账号、密码、token 不入库。

## 3. 工作流

### 第 1 步：建本地案件目录

```bash
python tools/new_case.py case-closing <YYYY-MM-DD-客户代号>
```

已有案件直接沿用原 `case.json`，不重复建、不覆盖。

### 第 2 步：填写 `case.json`

`new_case.py` 会从 `templates/case.template.json` 复制。字段解释见 `references/field-guide.md`。

**所有类别共同字段**：

- `案件类别`：`诉讼类` 或 `非诉讼类`（脚本会自动规范别名，但建议就写这两个值）；
- `案卷名称`（可留空，默认用委托人）、`委托人`、`案由`、`审级`、`管辖法院/仲裁委`、`合同编号`（本所口径：案卷编号、卷宗编号均取合同编号，可留空让脚本自动取）；
- `收案日期`取伙伴云“分案日期”；`承办律师`统一写张洁（本机 profile 的代理律师姓名）；
- `结案日期`、`归档日期`（`YYYY-MM-DD`，脚本统一成模板格式；`办案小结落款日期`可留空，默认用归档日期）；
- `承办结果`（一句话结果）、`案情简介` / `办案经过`（字符串数组，按时间顺序，每项一行）。

**诉讼类还需要**：`案件性质`（默认民事案件）、`客户类型`（默认自然人）、`裁判机构`、`卷宗编号`、`判决结果`。
**非诉讼类还需要**：`非诉类别`（默认民事）、`委托事项`、`办结结果`（留空时用 `承办结果`）。
非诉类的 `审级` 默认“不适用”、`管辖法院/仲裁委` 默认“无”；有仲裁/其他机构就按实际写。

`立卷人` 可留空，默认用本机 `config/profile.json` 的代理律师姓名；`_伙伴云记录`、`_原始材料` 可选，仅本地。

### 第 3 步：写正文的硬规则

- `案情简介`、`办案经过`只写有来源的节点（伙伴云服务记录、立案/缴费/开庭/送达/结案材料）；不编造日期、程序、金额或结果。
- 沿用模板的 `MMDD 事项` 短句；不复制模板原示例或别的案件内容。
- `承办结果` 与 `判决结果`（诉）/`办结结果`（非诉）一致，写“法院当庭调解”“离婚协议已交付”这类客观结果，不写胜诉承诺/主观评价。
- 不填“有无”列、考评分数、评查结果、保管期限等，除非用户明确给了资料。详见 `references/writing-rules.md`。

### 第 4 步：校验并生成

```bash
python skills/case-closing/scripts/build_case.py \
  skills/case-closing/cases/<case-id> --validate-only

python skills/case-closing/scripts/build_case.py \
  skills/case-closing/cases/<case-id>

# 已生成过、确认要覆盖时：
# ... build_case.py ... --force
```

脚本会：

- 读 `案件类别` → 选 诉讼类/非诉类 对应模板（输出四份，文件名自动带类别）；
- 合并本机 `config/profile.json`（`律所名称`、`代理律师姓名`、`代理律师电话`）；
- 按所选分支校验必填字段、模板占位符、日期顺序；
- 日期格式：诉讼类 `收案/结案日期`、全部 `归档日期` → `2026.11.27`；非诉类封面的受托/办结日期和办案小结落款 → `2026年11月27日`；
- 一次性生成四份 docx 到 `output/`，不写到别的目录；
- 发现 `【待核实】` 会提示（不阻断初稿）。

### 第 5 步：核对与交付

1. 按 `references/checklist.md` 逐项核对：四份文件中的姓名、案由、审级、法院/机构、日期、各类编号要一致；**确认选的是诉讼还是非诉分支**；
2. 用 Word/WPS 检查版面、分页、表格线；需要 PDF 用本地 Office 导出，不把客户文件传到在线转换；
3. 只交付本地目录：`skills/case-closing/cases/<case-id>/output/` 下相应四份；
4. 列出仍待核实的事实、依据和风险；提示“本文件系 AI 辅助整理，报结前须律师核对”；
5. 用户说“提交/存档”才用 `git-commit` skill；说“push/上传”才推送。客户资料永远不进入 Git。

## 4. 文件地图

| 文件 | 用途 |
|---|---|
| `templates/archive-list-litigation.docx` | 归档清单（诉讼类） |
| `templates/archive-list-nonlitigation.docx` | 归档清单（非诉讼类） |
| `templates/case-summary.docx` | 办案小结（两类通用） |
| `templates/file-cover-litigation.docx` | 卷宗封面（诉讼类） |
| `templates/file-cover-nonlitigation.docx` | 卷宗封面（非诉讼类） |
| `templates/performance-review.docx` | 律所报结考评表（两类通用，评分留白） |
| `templates/case.template.json` | 单一案件事实骨架（含 `案件类别`） |
| `references/partner-cloud.md` | 伙伴云检索与冲突处理 |
| `references/field-guide.md` | 每个字段的来源、格式、默认值、诉讼/非诉差异 |
| `references/writing-rules.md` | 办案小结写法与一致性 |
| `references/checklist.md` | 交付前检查 |
| `scripts/build_case.py` | 按类别选模板并一次生成四件套 |

## 5. 隐私红线

- 客户信息只写 `skills/case-closing/cases/<case-id>/` 或已授权、仅本人可用的伙伴云，不写进本文件、模板、references、README、提交信息。
- 模板已脱敏：不得把真实判决书、案号、身份证、电话、客户名单放回 `templates/`。
- 不 `git add -f`；不把客户材料发到未授权外部网站、在线 OCR/翻译/网盘。
- `config/profile.json` 只在本机，不提交。
