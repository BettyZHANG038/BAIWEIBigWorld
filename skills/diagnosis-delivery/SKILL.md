---
name: diagnosis-delivery
description: >-
  “诊断交付”婚姻家事接案分析与展示材料：从伙伴云读取对应客户的案情概述并结合本地材料，生成一份
  第三人称的《案情分析与服务方案》DOCX，以及一份只重写“03案件基本情况”“05案件分析”的
  《婚姻诊断书》PPT。适用于说“诊断交付”“做案情分析与服务方案”“做婚姻诊断书/诊断PPT”“给某客户做接案诊断”等请求；
  不用于诉讼文书起草（用 divorce-litigation），不用于已签约后的办案策略全案改写。
metadata:
  title: 诊断交付
  version: "0.1.0"
  language: zh-CN
  jurisdiction: 中国大陆
---

# 诊断交付

> 先完整阅读仓库根 `AGENTS.md`（尤其隐私红线）以及 `references/emotion-guidance.md`、`references/content-rules.md`、`references/checklist.md`。
> 真实客户信息只保存在本机 `skills/diagnosis-delivery/cases/<case-id>/` 或用户明确授权、仅本人可用的私密业务库；不得写进本文件、references、脚本或提交信息。`templates/` 仅保留已按规则完成隐私处理的模板。

## 1. 交付物与边界

每名客户由同一份 `case.json` 生成两份文件，输出在本地 `cases/<case-id>/output/`：

1. `01-案情分析与服务方案.docx`：单页内部作战图及面谈话术底稿。四段标题固定为：
   - `一　客户案情`：第三人称、纯事实、约 200 字；
   - `二　客户目标`：统一写为“**妥善处理婚姻问题**”；
   - `三　客户面临此现状和问题的情绪`：从“愤怒、内耗、恐惧、害怕”中选择并套用对应处理重点；
   - `四　我们提供的方案及差异化价值`：其中“方案”正文**逐段保留模板原文，不重写、不润色、不删改**；“差异化价值”根据本案主情绪及 `references/emotion-guidance.md` 中对应的律师价值，填写在 `case.json` 的 `差异化价值` 字段，生成时只替换这一段。未填写时沿用模板原文。
2. `02-婚姻诊断书.pptx`：27 页展示 PPT。**只重写 03 案件基本情况（第 10–11 页）与 05 案件分析（第 15–16 页）**；其余页面的版式、文字、图片、关系、动画等均保持模板原貌。封面客户称谓、律师自我介绍中的律师姓名属于已脱敏的身份占位符，由案件称谓与本机律师配置填入，不属于内容改写。
3. `07 成功案例`默认完全沿用模板。只有在你实际检索了本机材料、找到**更匹配**的已授权案例时，才可整体替换 07 节；没有或不确定就保留模板，不得编造案例。替换后仍须核对标题编号、性别/案情/诉求匹配及图片是否清晰、获授权。

**模板固定内容的风险提示**：文档第四部分的“方案”正文、PPT 除 03/05 之外的正文仍沿用模板，可能包含模板来源案特有的方案表述或诉求。生成后、对客户展示前，律师必须确认这些固定内容是否适用于当前客户；如不适用，应先修订模板，不可把不匹配内容当作当前客户事实。

## 2. 先读什么

1. `../../AGENTS.md`
2. 本文件
3. `references/emotion-guidance.md`：四种情绪与处理重点（用户口径，必须遵循）
4. `references/content-rules.md`：第三视角案情、目标、情绪分析、03/05 PPT 写作与字数规则
5. `references/checklist.md`：交付前逐项核对
6. `tools/new_case.py`、`config/profile.json` 的使用只按本文件命令，不手改链接或模板。

## 3. 工作流

### 第 1 步：找客户事实

1. 按用户提供的客户标识到伙伴云找到对应记录，读取“客户案情概述/婚姻历程/核心诉求/相关附件”等；同名或同客户多条记录时先确认是哪一条，不混用。
2. 同时读取用户提供的本地材料（原话、聊天、证件、协议等）用于核对；不把材料截图直接当作品输出。
3. 只记录可核实事实；金额、日期、子女、财产、过错等冲突时列为待核对，禁止编造或把推测写成事实。生成前不把客户资料发到未授权的外部网站或在线服务。

### 第 2 步：建本地案件目录

在仓库根运行（已存在则直接沿用，不覆盖）：

```bash
python tools/new_case.py diagnosis-delivery <YYYY-MM-DD-客户代号>
```

`new_case.py` 会建立 `cases/<case-id>/case.json`（从 `templates/case.template.json` 复制）和 `output/`。

### 第 3 步：填写 `case.json`

以 `templates/case.template.json` 为字段清单（完整解释见 `references/content-rules.md`）：

- `客户称谓`：脱敏称谓，如“李女士/王先生”；不用真实全名。
- `副标题`：按模板格式概括，如“——女方离婚纠纷（2018年结婚，育有一子）”。
- `报告月份`：`YYYY年M月`；文档会格式化为“YYYY 年 M 月”。
- `客户目标`：固定、逐字填写 `妥善处理婚姻问题`。
- `客户案情`：第三人称、约200字（允许180–240字，不含空白），只写事实，不用“我/你/您”，不作侮辱性评价或结果承诺。
- `情绪分析`：从 `愤怒、内耗、恐惧、害怕` 选择；第一项为主情绪，必要时最多再补1项次要情绪，禁止自己新增类型。每项写“情绪+客户具体表现+她真正担心/缺失的力量+对应处理重点”。不得把四种全部堆给一个客户。
- `差异化价值`：以律师视角写清“主情绪对应的律师价值是什么、我们会怎样做到”，用于替换单页文档第四部分的对应段落。只写正文，不重复“差异化价值：”标签；不能空泛复述情绪或承诺结果，不能以恐吓、贬低对方或催促逼单作为卖点。四类情绪的律师价值见 `references/emotion-guidance.md`。
- `展示PPT.案件基本情况`：按模板三段式写时间线、婚后家庭生活、矛盾现状与对方态度；客户统一称“您”，只写事实，建议330–400字。
- `展示PPT.子女情况`：子女数量、年龄、抚养安排、现居/就学环境等；无子女写“婚后未生育子女。”
- `展示PPT.财产情况`：必须依次填写六项固定标签——房产、车辆、存款、公积金、基金、股票、公司股权、经营性资产、债权债务；注意 JSON 中前两项各为独立项目，标签文本依次是 `房产`、`车辆`、`存款、公积金`、`基金、股票`、`公司股权、经营性资产`、`债权债务`。每项写已知事实，无写无，不明确写待核实，不编造数字。
- `展示PPT.案件分析`：情感层面、财产层面、子女层面各200–300字；以“您”称呼客户，先看见付出、再讲不对等/风险，最后给行动方向，不引法条、不作胜诉或金额承诺；可用 `**关键句**` 标记金色重点，避免整段加粗或负面恐吓。
- `展示PPT.总结`：450–700字，按模板“经过以上分析……→律师介入的必要性→方案与陪伴→力量回归”逻辑写；末段必须包含固定方案名称 `谈判争取最优解、诉讼兜底`，与模板第06节一致，不要另造方案。
- 全部字段不得残留 `【待填写】`、`XX`、`____`、`{{...}}` 等占位符。

### 第 4 步：生成两份文件

```bash
python skills/diagnosis-delivery/scripts/build_delivery.py \
  skills/diagnosis-delivery/cases/<case-id>
```

- 默认已存在输出时拒绝覆盖；确认重做时加 `--force`。
- 只校验不写入：加 `--validate-only`。
- 可选替换成功案例：在确实找到更合适的本地已授权素材后加 `--donor07 <素材.pptx>`；脚本只替换07节，其他固定页面仍需不变。无法确认“更合适”就**不加**该参数，沿用模板07节。
- 也可单独运行 `scripts/build_case_analysis.py`、`scripts/build_diagnosis_ppt.py`；日常直接使用 `build_delivery.py`。

### 第 5 步：渲染检查与交付

1. 打开生成的 DOCX：确认单页/分页正常、四段齐全、标题未被压、客户称谓/案情正确；“方案”正文与模板逐段一致，差异化价值已按本案主情绪写入且符合对应律师价值。
2. 使用 `document_render` 检查 PPT 的封面、第03/05各页（10、11、15、16）；若替换了07，再检查全部07案例页；核对文字不溢出、最后一行不压底、无上一位客户内容残留。其余固定页面可按需抽检第6页海报、第1–8/13/18–27页是否与模板一致。
3. 运行 `scripts/verify_delivery.py <case-dir>`：只做本地只读校验，核对字数、固定文案、其他幻灯片语义不变、无占位符残留、生成文件位于 `cases/`。
4. 向用户交付 `cases/<case-id>/output/` 下两个本地路径，列出仍需律师核实的事实、金额和风险；提示“本文件系 AI 辅助制作，须律师审阅后用于面谈/对外展示”，并说明模板固定部分可能需按当前客户确认适用性。
5. 如用户说“提交/存档”，转 `git-commit` skill；如用户明确说“push/上传”，才推送。

## 4. 角色与风格

- 文档《案情分析与服务方案》是**内部**底稿：案情用第三人称“女方/男方/客户称谓”，目标、情绪分析保持专业共情，不写空泛口号；“方案”正文沿用模板，差异化价值按主情绪对应的律师价值定制。
- PPT 是**对客户展示**的材料：03只写事实，05以“您”称呼、做共情与行动分析；不羞辱客户或对方、不承诺裁判/金额、不教唆违法取证或转移财产。
- 模板固定内容（如07案例截图）保持原样；使用前确认所内已授权，不自行打码或修改，也不得把案件隐私写入模板/技能文件或提交信息。

## 5. 命令与文件

```bash
python tools/new_case.py diagnosis-delivery <case-id>
python skills/diagnosis-delivery/scripts/build_delivery.py skills/diagnosis-delivery/cases/<case-id>
python skills/diagnosis-delivery/scripts/build_delivery.py skills/diagnosis-delivery/cases/<case-id> --validate-only
python skills/diagnosis-delivery/scripts/build_delivery.py skills/diagnosis-delivery/cases/<case-id> --force
python skills/diagnosis-delivery/scripts/verify_delivery.py skills/diagnosis-delivery/cases/<case-id>
```

| 文件 | 用途 |
|---|---|
| `templates/case-analysis.template.docx` | 脱敏后的单页四段式文档模板；“方案”正文固定，差异化价值可按案件替换 |
| `templates/diagnosis-deck.template.pptx` | 脱敏后的27页PPT模板；仅03/05内容可重写 |
| `templates/case.template.json` | 单一案件事实/展示内容 JSON 骨架 |
| `scripts/build_case_analysis.py` | 按模板生成 DOCX；保留固定段落 |
| `scripts/build_diagnosis_ppt.py` | 更新 PPT 的03/05并校验其余页面语义未变 |
| `scripts/build_delivery.py` | 一次生成两份交付物 |
| `scripts/diagnosis_content.py` | 共用字段映射、字数与称谓校验 |
| `scripts/verify_delivery.py` | 交付后的只读一致性/固定内容/隐私检查 |
| `references/emotion-guidance.md` | 用户给定四种情绪与处理重点 |
| `references/content-rules.md` | 字段、结构、字数、写法与常见错误 |
| `references/checklist.md` | 交付前检查 |
