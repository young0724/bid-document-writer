# bid-document-writer

> **仓库可见性：Public（公开）** —— 任何人都可访问、克隆和下载本仓库内容。

一个用于撰写投标文档的 WorkBuddy Skill。把招标文件、项目素材或历史标书转化为结构完整、可直接交付的投标 Word 文档，覆盖通信/音视频/呼叫中心与 IT/软件/系统集成领域。

## 能力范围

- **完整投标文件**：商务标 + 技术标 + 响应表 + 附件
- **技术标专项**：技术方案、实施计划、服务保障、团队与案例
- **招标文件逐条响应**：解析招标要求，生成需求响应表 / 技术商务偏离表
- **模板仿写**：读取企业模板或历史标书，先脱敏再复用结构与话术

## 安装

将仓库内容放到 WorkBuddy 用户级 skill 目录（重启会话后生效）：

```bash
git clone https://github.com/young0724/bid-document-writer.git
mkdir -p ~/.workbuddy/skills/
cp -r bid-document-writer ~/.workbuddy/skills/
```

Windows PowerShell：

```powershell
git clone https://github.com/young0724/bid-document-writer.git
Copy-Item -Recurse bid-document-writer "$env:USERPROFILE\.workbuddy\skills\"
```

## 使用

在 WorkBuddy 中说：

- 「写一份 XX 项目技术标」，并把招标文件 / 模板一起提供
- 「按这份招标文件生成需求响应表」
- 「照这个历史标书的格式写一份新的」

Skill 会自动判断走哪条路径。生成后需在 Word / WPS 中全选（Ctrl+A）按 F9 更新目录页码。

## 目录结构

```
SKILL.md                          触发条件、决策树、七步工作流、硬性规则
references/
  bid-structure.md                商务标/技术标/响应表标准结构与裁剪规则
  writing-guidelines.md           投标语言风格、四段式写法、得分点与废标点
  compliance-matrix.md            逐条响应表字段、偏离判定与引用一致性
  domain-communication.md         通信/音视频/呼叫中心术语、方案要点与指标
  domain-it.md                    IT/软件/系统集成方案要点与实施方法论
  template-imitation.md           从企业模板或历史标书提取结构与风格
  quality-checklist.md            交付前自检清单
  docx-input-schema.md            build_docx.py 输入 JSON 规范
scripts/
  build_docx.py                   结构化内容转 .docx（依赖 python-docx）
assets/templates/
  bid-outline.md                  标准投标文档 Markdown 骨架
  input-example.json              build_docx.py 最小可运行输入示例
```

## 写作约定

- 无法确认的资质、业绩、人员、报价、日期一律写 `[待填写：xxx]`，不编造事实。
- 实质性条款不得负偏离；响应表固定六列，一行一条，不合并不跳过。
- 招标文件的硬性要求优先于内置模板与写作习惯。

## 依赖

- Python 3 + `python-docx`（`pip install python-docx`）

## 可见性说明

本仓库为 **Public**：无需授权即可查看和克隆。若后续改为 Private，README 内容不受影响，但访问将需要相应权限。
