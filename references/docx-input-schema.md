# build_docx.py 输入 JSON 规范

## 顶层结构

```json
{
  "meta": { "...": "..." },
  "cover": true,
  "toc": true,
  "blocks": [ { "type": "...", "...": "..." } ]
}
```

`cover`、`toc` 为布尔值，缺省为 `true`。`blocks` 按数组顺序渲染。

## meta 字段

| 字段 | 说明 | 缺省值 |
| --- | --- | --- |
| title | 封面主标题 | 投标文件 |
| subtitle | 封面副标题，如「技术标」 | 空 |
| project | 项目名称 | 空 |
| tenderer | 招标方 | 空 |
| bidder | 投标方 | 空 |
| date | 落款日期 | 空 |
| confidentiality | 保密标记 | 空 |
| header | 页眉文字 | 空 |
| footer | 页脚文字，支持 `{PAGE}` `{NUMPAGES}` 域标记 | 第 {PAGE} 页 / 共 {NUMPAGES} 页 |

meta 中任意字段缺省均可。`{PAGE}` / `{NUMPAGES}` 会被替换为 Word 页码域。

## block 类型

| type | 必填字段 | 可选字段 | 说明 |
| --- | --- | --- | --- |
| heading | level, text | — | level 取 1～4，对应 Word 标题 1～4，自动进入目录 |
| paragraph | text | — | 正文段落，首行缩进 2 字符，1.5 倍行距 |
| list | items | ordered | ordered=false 为项目符号，true 为编号列表 |
| table | header, rows | caption, widths | header 为字符串数组，rows 为二维数组，widths 为厘米数值数组 |
| callout | text | — | 灰底强调框，用于重要提示或偏离说明 |
| placeholder | text | — | 黄色高亮，用于 `[待填写：xxx]` |
| image | path | width | 插入图片，width 为厘米数值 |
| page_break | — | — | 插入分页符 |

## 文本约定

- 正文中任何 `[待填写：xxx]` 子串都会自动黄色高亮，无需使用 `placeholder` 块。
- 文本中的 `\n` 会渲染为段内换行。
- 表格 `rows` 的行数、`header` 的列数必须一致；`widths` 长度应与列数一致。
- 图片 `path` 使用绝对路径或相对输入 JSON 的路径；Windows 路径建议用 `/` 或双反斜杠。

## 最小示例

见 `assets/templates/input-example.json`：

```bash
python "<skill_dir>/scripts/build_docx.py" "<skill_dir>/assets/templates/input-example.json" output.docx
```

## 目录说明

目录以 Word 域写入，脚本不会预生成页码。生成后需在 Word/WPS 中打开文档，全选（Ctrl+A）后按 F9 更新域，目录页码才会显示。若用户无法更新，可退回使用 `heading` 列表手工生成纯文本目录。

## 排版扩展

脚本固定使用宋体正文、黑体标题、Table Grid 表格。如需企业 logo、水印、页眉图片、交叉引用等精细排版，将生成的 docx 交给 `workbuddy-docx` skill 做二次美化。
