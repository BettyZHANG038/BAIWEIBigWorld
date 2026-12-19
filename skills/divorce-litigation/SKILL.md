---
name: divorce-litigation
description: >-
  中国大陆离婚诉讼（女方为原告）文书生成：根据当事人信息，在本 skill 的本地案件目录生成
  要素式民事起诉状、代理词和证据清单。适用于“起诉离婚、要素式起诉状、离婚代理词、女方离婚诉讼、
  离婚证据清单”等请求。默认模板对应“女方起诉、无子女、主张无共同财产/共同债务”的案情；
  不适用于协议离婚草稿、非诉谈判、男方起诉，或涉及子女抚养/财产分割争议的重大改版。
metadata:
  title: 离婚诉讼（女方代理）
  version: "0.1.0"
  language: zh-CN
  jurisdiction: 中国大陆
---

# 离婚诉讼（女方代理）

> 必须先读仓库根 `AGENTS.md`（尤其第 1 节隐私红线）。客户信息只允许写进本 skill 的
> `cases/<case-id>/`；任何情况下不得写入本文件、`templates/`、`references/` 或提交信息。

## 1. 何时使用 / 不用

**使用**：委托人是女方（原告），拟向法院起诉离婚，要出：

1. `民事起诉状（要素式）`（含 34 项要素表、事实和理由、落款）
2. `代理词`
3. `证据清单`（可选，视案件需要）

**本版模板的默认事实结构（来自首案）**

- 原告=女方，被告=男方；无子女；
- 主张无夫妻共同财产、无共同债务；
- 主要离婚理由：婚前了解不足、被告长期无业不履行家庭义务、冷暴力/脾气暴躁、酒后阻止原告回娘家、以争吵/离婚要挟索要彩礼、双方曾共同申请离婚登记而本次被告拒绝配合、家庭关系疏离。

**不要直接用本默认模板的情况**

- 委托人不是女方（原告不是女方）→ 停下，向用户确认，另行建 skill；
- 有子女（抚养权/抚养费/探望）→ 先改要素表与事实部分，不能仍填“无”；
- 有房产/车辆/存款等共同财产或共同债务 → 改 `夫妻共同财产要素`、`...情况`、代理词第三部分；
- 已涉及家暴保护令、过错损害赔偿、家务补偿等特别请求 → 按 `references/legal-basis.md` 评估后增加；
- 协议离婚、离婚协议起草、纯谈判 → 不是本 skill。

如果用户给的事实与默认结构不同，**先说明差异并确认是否需要改模板**；不确定就只生成初稿并在交付中显著标注风险，不能把“无”机械套上。

## 2. 先读什么

1. 根 `AGENTS.md`（所有规则与隐私）
2. 本文件
3. `references/field-guide.md`（每个 `case.json` 字段的写法）
4. `references/argument-framework.md`（代理词论证骨架）
5. `references/checklist.md`（交付前逐项核对）
6. `references/legal-basis.md`（引用法条时逐条核对）

不要一次把所有 references 读进上下文；先读 field-guide 和 checklist，写代理词前读 argument-framework / legal-basis。

## 3. 工作流

### 第 1 步：建案件目录

在仓库根运行（或确保 `case-id` 不重复）：

```bash
python tools/new_case.py divorce-litigation <YYYY-MM-DD-客户代号>
# 例：python tools/new_case.py divorce-litigation 2026-12-04-王女士
```

可加 `--from <用户原始文件...>` 复制到 `cases/<id>/source/`。
若用户说“继续/改上次那个”，先在该目录找到已有 `case.json`，不要重复建案。

### 第 2 步：写 `case.json`

- 路径：`skills/divorce-litigation/cases/<case-id>/case.json`
- 以 `templates/case.template.json` 为骨架（`new_case.py` 已自动复制）；按 `field-guide.md` 填。
- **不知道的事实写 `【待核实】`，绝不编造**。只问真正阻塞的事实，一次问一批。
- 当事人姓名等暂缺可先 `×××` 并告知；身份证号/电话属于敏感信息，只放在 case.json。
- 律师身份从本机 `config/profile.json` 自动读取；若缺失，运行 `./setup.sh`（或 copy `config/profile.example.json` 为 `profile.json` 后填一次）。

字段很多，但绝大多数是当事人/法院/日期 + 两段长文案（`婚姻事实`、`代理词正文`）。写长文案时：

- `婚姻事实`：用 `**一、小标题**` 分节，一行一段；事实顺序参照模板中的七层结构。
- `代理词正文`：用 `## ` 一级标题、`### ` 二级标题、`> ` 法条引文、普通行正文；每个换行即一段。
- 具体写法见 `field-guide.md` 第 5、6 节。

### 第 3 步：生成

```bash
python skills/divorce-litigation/scripts/build_case.py \
  skills/divorce-litigation/cases/<case-id>
```

脚本会读取：

- `config/profile.json`（律师身份，本机）
- `cases/<case-id>/case.json`（本案事实）
- `templates/complaint-element.docx` → `output/01-民事起诉状（要素式）.docx`
- `templates/argument.docx` → `output/02-代理词.docx`
- `templates/evidence-list.docx` → `output/03-证据清单.docx`（仅在 `证据清单` 非空时生成）

脚本会在生成后检查：无残留 `{{...}}`；若有 `【待核实】` 或 `×××` 会给出警告（不阻断，便于先出初稿）。
如生成失败（缺字段/字段含换行但不是独立段落），按错误提示改 case.json 后重跑。

### 第 4 步：自检与修改

1. 读 `references/checklist.md`，逐项过（尤其当事人、日期、金额、管辖、法条）。
2. 需要修改内容：**改 case.json → 重跑 build_case**，不要只手改 output（会与唯一真源不一致）。
3. 需要改版式/固定文字：改 `templates/*.docx`，不要改生成脚本里的临时替换。
4. 如果 `case.json` 有 `【待核实】`，交付时逐项列出让律师补；不得悄悄删除或假填。
5. 可以用 Word/WPS/LibreOffice 打开检查版式；输出 docx 不自动转 PDF（需要的话由用户用 Word 导出，避免字体替代）。

### 第 5 步：交付回复

回复用户时包含：

- 本地输出路径（`.../cases/<case-id>/output/01-...docx` 等）；
- 哪些字段是占位/待核实、需要用户补；
- 关键法律风险（彩礼返还、冷暴力举证、管辖、第一次判离预期等，按案情挑重点）；
- 一句“本文件系 AI 辅助起草，须律师审阅后提交法院”。

**不要**在回复里再生成一份公开文件或在提交信息里写客户信息。

## 4. 隐私边界

- `cases/` 已被 `.gitignore` 忽略；**禁止** `git add -f`。
- 客户事实只写 `cases/<case-id>/case.json`；不要写进 SKILL/templates/references/README/commit message。
- 不要在以下操作中使用客户信息：外部网页搜索、在线 OCR/翻译、第三方转换网站、云盘上传、外部 API。
- `config/profile.json` 也是本机的，不提交。
- 交付前运行 `python tools/lint.py`；不要 push（除非用户明确要求）。

## 5. 常见事实缺口（问到即停）

如果用户只给了零散描述，至少确认这些再写实质性文书：

- 原告、被告的完整身份信息；被告住所地/经常居住地（管辖）；
- 结婚登记日、结婚证号、登记机关；
- 是否有子女、是否有共同财产/共同债务（即使答案是“无”也要确认）；
- 彩礼/四金/改口费/嫁妆/家具家电的金额、现状与凭证；
- 主要离婚事实的时间、频率、有无证据、是否报警/求助过；
- 是否第一次起诉，是否调解，是否有分居；
- 诉讼请求是否仅离婚、财产/债务/子女如何处理；
- 是否申请保全、是否接受电子送达。

不得为了“把表填满”而虚构事实；用户没说的写待核实。

## 6. 命令速查

```bash
# 环境（新机器一次）
./setup.sh                         # Windows: setup.cmd
python tools/setup.py --check
python tools/lint.py

# 本 skill
python tools/new_case.py divorce-litigation <case-id>
python skills/divorce-litigation/scripts/build_case.py skills/divorce-litigation/cases/<case-id>
```

## 7. 模板占位符与数据流

`case.json` + `config/profile.json` → `tools/docx_fill.py` → 模板占位符 `{{字段名}}` 替换 → `output/*.docx`。

字段含义、默认选项块和轻量格式标记见 `references/field-guide.md`。
如果用户要求增加第三种文书（例如调查取证申请），在 `templates/` 加模板并在 `build_case.py` 增映射；不要另写一份重复的 skill。
