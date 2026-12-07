---
name: bid-document-writer
description: 写投标文档、标书、投标文件、技术标、商务标、招标需求逐条响应、技术或商务偏离表、投标方案 Word 成品时使用；适用于通信、音视频、呼叫中心、IT 软件与系统集成项目，支持基于企业模板或历史标书仿写。Use when writing bid/tender documents, proposals, RFP responses, compliance matrices, or generating a submission-ready .docx bid file.
agent_created: true
---

# Bid Document Writer

## Overview

把招标文件、项目素材或历史标书转化为结构完整、可交付的投标 Word 文档。覆盖完整投标文件（商务标 + 技术标 + 响应表）、技术标专项、招标文件逐条响应三类场景；内置通信/音视频/呼叫中心与 IT/软件/系统集成领域的方案要点；对缺失事实使用统一占位符，不编造资质、业绩、人员、报价与日期。

## When to Use This Skill

- 用户要求写「投标文件 / 标书 / 投标方案 / 技术标 / 商务标 / 应答文件」。
- 用户提供招标文件、采购需求、评分办法，要求「逐条响应」「做偏离表」「按评分点写」。
- 用户已有零散素材，需要整理成带封面、目录、页码、响应表的 Word 成品。
- 用户提供历史标书或企业模板，要求「照这个格式写一份新的」。

## Workflow Decision Tree

| 输入情况 | 执行路径 |
| --- | --- |
| 有招标文件 + 有企业模板/历史标书 | 解析要求 → 提取模板结构与话术 → 按模板仿写 → 生成 docx |
| 有招标文件，无模板 | 解析要求 → 选标准结构 → 逐条响应 → 生成 docx |
| 无招标文件，有模板 | 提取模板结构 → 按项目信息填充 → 生成 docx |
| 无招标文件，无模板 | 选标准结构 → 按项目素材撰写 → 生成 docx |
| 只需响应表 | 只读 `references/compliance-matrix.md`，生成表格后写入 docx |

## Workflow

### Step 1: 收集输入并标记缺项

- 确认项目要素：项目名称、招标编号、招标方、投标方、标包、截止时间、评分办法、资质与业绩要求、报价、交付周期、联系人。
- 明确区分「材料已给出」与「需要推断」。凡无法从材料确认的企业名称、资质等级、业绩数据、人员姓名、报价、证书编号、日期，一律写作 `[待填写：xxx]`，禁止编造。
- 检查是否存在企业模板或历史标书。存在时读取 `references/template-imitation.md`，先提取结构与语言风格再动笔。

### Step 2: 解析招标文件（如有）

- 读取 `.docx` / `.pdf` / `.txt` 招标文件。PDF 走 `workbuddy-pdf` 流程；Office 文件走 `workbuddy-office-routing` 流程；表格类需求走 `workbuddy-sheetagent` 流程。
- 提取六类信息：资格审查项、实质性/废标条款、评分细则、技术与服务需求、商务与合同条款、格式与递交要求。
- 形成结构化清单 `requirements`，字段为「条款号、原文摘要、类型、优先级、拟响应方式」，作为后续写作与响应表的唯一依据。
- 对每条实质性要求标注 `[实质性]`，正文与响应表必须双重覆盖。

### Step 3: 选定文档结构

- 读取 `references/bid-structure.md`，按项目类型裁剪章节。
- 完整投标文件 = 商务标 + 技术标 + 响应表 + 附件；技术标单独交付时保留技术方案与响应表；招标文件逐条响应场景只生成响应表与必要说明。
- 招标文件的格式、字数、页数、签章要求优先于内置结构。
- 用户要求先看大纲时，先输出目录待确认，再展开正文；默认直接成稿。

### Step 4: 编写正文

- 读取 `references/writing-guidelines.md`，并按项目领域读取 `references/domain-communication.md`（通信/音视频/呼叫中心）或 `references/domain-it.md`（IT/软件/系统集成）。
- 每个技术章节采用「需求引用 → 方案设计 → 实现路径 → 可验证指标」四段式，并写明对应招标条款号。
- 指标优先引用招标文件要求；招标文件未给定时写区间并注明「以项目实际调研为准」，避免无法兑现的绝对承诺。
- 邮箱、电话、金额、日期等具体值保持与招标文件一致，不做替换或推算。

### Step 4.5: 指标数值强制确认（不可跳过）

领域参考文档中的指标数值（如 MOS ≥ 4.0、时延 ≤ 150 ms、并发 ≥ N）是**写作模板，不是本项目的可兑现承诺**。任何数值写入正文或响应表前，必须先判定来源并按对应方式处理：

| 来源 | 判定条件 | 处理方式 |
| --- | --- | --- |
| 招标文件明确要求 | 招标文件给出具体数值或阈值 | 直接引用，写明条款号 |
| 用户书面确认的实测 / 承诺值 | 用户明确提供并确认该数值可作为承诺 | 写入正文，注明数据来源 |
| 领域参考模板值 | 仅来自 `domain-*.md` 的「可量化指标参考」 | **禁止直接写为承诺**；先向用户确认，未确认则写 `[待填写：指标名及数值]` |

**强制动作**：凡是拟写入的指标数值属于「领域参考模板值」，必须先向用户逐项列出并询问「这些数值是否可作为本项目承诺？」——得到用户明确答复后才可按答复写入；用户未答复、答复模糊或明确不确认时，一律写为 `[待填写：xxx]` 占位符，并在交付时列入占位符清单。

- 不得用「行业通用值」「常规水平」「参考典型值」等理由跳过确认。
- 不得把参考值改写为承诺句（如「我方保证 MOS ≥ 4.0」）后绕过确认。
- 同一指标在正文与响应表中出现时，数值必须一致，且使用同一来源判定结果。
- 用户确认过的数值要在交付说明中列出，便于后续留痕与复核。

### Step 5: 生成逐条响应表

- 读取 `references/compliance-matrix.md`。
- 覆盖 `requirements` 的全部条款，不合并、不跳过；响应程度只写「无偏离 / 正偏离 / 负偏离」。
- 实质性条款不得负偏离；正文与证明材料位置必须与响应表互相引用。
- 表格作为 docx 表格写入，不退化成 Markdown 文本。

### Step 6: 生成 Word 成品

- 按 `references/docx-input-schema.md` 组装输入 JSON，可直接复制 `assets/templates/bid-outline.md` 作为章节骨架。
- 运行：`python "<skill_dir>/scripts/build_docx.py" <input.json> <output.docx>`
- 脚本生成封面、自动目录域、标题层级、页眉页脚与页码、表格、占位符高亮。
- 提醒用户在 Word/WPS 中打开后全选按 F9 更新目录（目录域需首次刷新）。
- 若需要公司 logo、水印、交叉引用、复杂页眉等精细排版，转 `workbuddy-docx` skill 做二次美化。

### Step 7: 交付前自检

- 按 `references/quality-checklist.md` 逐项核对形式、内容、一致性、实质性条款四项。
- 汇报输出路径与全部 `[待填写：xxx]` 占位符清单，用 `present_files` 展示成品。

## Critical Rules

- 绝不编造企业资质、业绩、人员、报价、日期、证书编号等事实性内容。
- 领域参考中的指标数值仅为写作模板，未经用户书面确认不得作为承诺写入；不得跳过 Step 4.5 的强制确认。
- 绝不遗漏实质性条款，绝不把负偏离写成无偏离。
- 占位符格式统一为 `[待填写：xxx]`，并在交付说明中完整列出。
- 招标文件的硬性要求优先于内置模板与写作习惯。
- 仿写历史标书前先脱敏，只复用结构、话术与排版，不复用旧项目的具体数值。

## Resources

- `references/bid-structure.md` — 商务标、技术标、响应表的标准章节结构及裁剪规则。
- `references/writing-guidelines.md` — 投标语言风格、四段式写法、得分点与废标点、措辞对照。
- `references/compliance-matrix.md` — 逐条响应表字段定义、响应程度判定与引用规则。
- `references/domain-communication.md` — 通信/音视频/呼叫中心术语、方案要点与可量化指标。
- `references/domain-it.md` — IT/软件/系统集成方案要点与实施方法论。
- `references/template-imitation.md` — 从企业模板或历史标书提取结构、风格与排版的方法。
- `references/quality-checklist.md` — 交付前自检清单。
- `references/docx-input-schema.md` — `build_docx.py` 输入 JSON 的完整字段说明。
- `scripts/build_docx.py` — 结构化内容转 .docx 成品的确定性脚本（依赖 python-docx）。
- `assets/templates/bid-outline.md` — 标准投标文档 Markdown 骨架，可直接改写为 JSON。
- `assets/templates/input-example.json` — `build_docx.py` 的最小可运行输入示例。
