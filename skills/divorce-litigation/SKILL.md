---
name: divorce-litigation
description: >-
  中国大陆离婚诉讼（女方为原告）文书生成：根据当事人信息，在本 skill 的本地案件目录生成
  要素式民事起诉状、代理词和证据清单。适用于“起诉离婚、要素式起诉状、离婚代理词、女方离婚诉讼、
  离婚证据清单”等请求。`complaint-element.docx` 是保留示例正文的脱敏新版模板，`complaint-element.generic.docx` 是供生成器全参数化的同版模板；使用前必须按本案事实、证据和当事人确认的诉请逐项填写，不得把示例内容套给其他案件；
  不适用于协议离婚草稿、非诉谈判、男方起诉，或事实、诉请未核实的案件。
metadata:
  title: 离婚诉讼（女方代理）
  version: "0.1.0"
  language: zh-CN
  jurisdiction: 中国大陆
---

# 离婚诉讼（女方代理）

> 必须先读仓库根 `AGENTS.md`（尤其第 1 节隐私红线）。客户信息只允许写进本 skill 的
> `cases/<case-id>/` 或用户授权、仅本人可用的私密业务库，不得写进本文件、`references/` 或其他非模板入库文件。
> `templates/` 是唯一例外：入库前必须按 `AGENTS.md` 完成姓名、身份证号码、地址、电话、出生日期及元数据的隐私处理，其余内容可以保留。

## 1. 何时使用 / 不用

**使用**：委托人是女方（原告），拟向法院起诉离婚，要出：

1. `民事起诉状（要素式）`（含 34 项要素表、事实和理由、落款）
2. `代理词`
3. `证据清单`（可选，视案件需要）

**模板与填写规则（使用前必读）**

- `templates/complaint-element.docx` 是用户提供的新版起诉状脱敏参照模板：所有自然人姓名、身份证号码、地址、电话、出生日期已替换为占位符，**其余案情、诉讼请求、金额、日期与版式保持新模板原文**。不要直接把它交付给其他当事人。
- `templates/complaint-element.generic.docx` 是同一新版格式的全参数化副本，供 `build_case.py` 从 `case.json` 填充身份、诉请、事实理由、诉请依据等字段；“对纠纷解决方式的意愿”板块固定。两版如有版式改动应同步维护。
- 填写必须使用本案经核对的事实、证据及当事人明确授权。生成文书不得残留 `{{...}}`，不得把其他案件或示例的姓名、金额、日期、诉请带入。
- `templates/argument.docx`、`templates/evidence-list.docx` 与本版使用同一套 `case.json` 字段；生成前仍须核对诉请、事实、证据、日期、金额一致，不能把旧默认的“无子女/无财产债务”机械套上。
- 委托人不是女方（原告不是女方）→ 停下，向用户确认，另行建 skill；协议离婚、离婚协议起草、纯谈判 → 不是本 skill。
- 涉及家暴保护令、离婚损害赔偿、经济补偿、经济帮助等请求 → 按 `references/legal-basis.md` 评估请求基础、证据和金额，并由当事人明确授权后写入，不得因模板中有选项就照抄。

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
- 当事人姓名等暂缺可先 `×××` 并告知；身份证号/电话属于敏感信息，只放在 `case.json`／`config/profile.json` 或用户授权的私密业务库。
- 律师身份从本机 `config/profile.json` 自动读取；若缺失，运行 `./setup.sh`（或 copy `config/profile.example.json` 为 `profile.json` 后填一次）。

字段很多，但绝大多数是当事人/法院/日期 + 两段长文案（`婚姻事实`、`代理词正文`）。生成器使用的 `complaint-element.generic.docx` 已全参数化，变量由 `case.json` 驱动；写长文案时：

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
- `templates/complaint-element.generic.docx`（全参数化生成模板）→ `output/01-民事起诉状（要素式）.docx`
- `templates/argument.docx` → `output/02-代理词.docx`
- `templates/evidence-list.docx` → `output/03-证据清单.docx`（仅在 `证据清单` 非空时生成）

脚本会在生成后检查：无残留 `{{...}}`；若有 `【待核实】` 或 `×××` 会给出警告（不阻断，便于先出初稿）。这些自动检查**不能发现模板中固定的示例案情是否与当前当事人匹配**，必须由律师或 AI 逐项人工核对。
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

- **除模板外，客户信息不上库。** `cases/` 已被 `.gitignore` 忽略；**禁止** `git add -f`。客户信息可按授权保存在本机 `cases/` 或仅本人可用的私密业务库。
- 客户事实只写 `cases/<case-id>/case.json` 或授权的私密库；不要写进 SKILL、references、README、其他非模板入库文件或 commit message。
- `templates/` 是唯一例外：以真实文书制作模板时，必须先把所有自然人姓名、身份证号码、地址、电话、出生日期等直接身份或联系信息替换为占位符或匿名值，并清理作者等元数据；其余案情、诉请、金额、日期和版式可以保留。未处理的真实文书不得入库。
- 除用户明确授权、仅本人可用的私密业务库外，不要在其他网页搜索、在线 OCR/翻译、第三方转换网站、云盘/网盘上传或外部 API 中使用客户信息。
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
`complaint-element.docx` 只对直接身份/联系字段使用占位符，保留新版示例正文；`complaint-element.generic.docx` 将身份、联系、诉讼请求、事实理由、诉请依据等变量全部参数化，其中“纠纷解决方式的意愿”板块保持固定。其他模板或占位符的适用范围仍须逐案核对。
如果用户要求增加第三种文书（例如调查取证申请），在 `templates/` 加模板并在 `build_case.py` 增映射；不要另写一份重复的 skill。
