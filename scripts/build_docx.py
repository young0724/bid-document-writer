#!/usr/bin/env python3
"""Build a submission-ready bid .docx from a structured JSON input.

Usage:
    python build_docx.py <input.json> <output.docx>

Requires: python-docx (pip install python-docx)
See references/docx-input-schema.md for the input format.
"""

import argparse
import json
import os
import re
import sys

try:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
except ImportError:
    sys.stderr.write("Missing dependency: python-docx. Install with: pip install python-docx\n")
    sys.exit(1)


PLACEHOLDER_RE = re.compile(r"(\[待填写：[^\]]*\])")
DEFAULT_FOOTER = "第 {PAGE} 页 / 共 {NUMPAGES} 页"


def set_east_asia(run, font_name):
    """Set the East Asian font on a run so Chinese text renders with the intended typeface."""
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), font_name)
    run.font.name = font_name


def add_run(paragraph, text, *, bold=False, size=None, font="宋体", highlight=True):
    """Add a run, splitting out [待填写：...] placeholders for yellow highlighting."""
    parts = PLACEHOLDER_RE.split(text) if highlight else [text]
    for part in parts:
        if not part:
            continue
        run = paragraph.add_run(part)
        set_east_asia(run, font)
        if bold:
            run.bold = True
        if size is not None:
            run.font.size = Pt(size)
        if highlight and PLACEHOLDER_RE.fullmatch(part):
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW
    return paragraph


def add_field(paragraph, instruction, placeholder_text=""):
    """Insert a Word field (e.g. PAGE, NUMPAGES, TOC) into a paragraph."""
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = placeholder_text
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instr, separate, text, end):
        run._r.append(element)
    return run


def add_footer_text(paragraph, template):
    """Render footer text, replacing {PAGE} and {NUMPAGES} with real Word fields."""
    tokens = re.split(r"(\{PAGE\}|\{NUMPAGES\})", template)
    for token in tokens:
        if not token:
            continue
        if token == "{PAGE}":
            add_field(paragraph, "PAGE", "1")
        elif token == "{NUMPAGES}":
            add_field(paragraph, "NUMPAGES", "1")
        else:
            add_run(paragraph, token, size=9)


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def configure_styles(doc):
    normal = doc.styles["Normal"]
    normal.font.size = Pt(12)
    for style_name, size in (
        ("Heading 1", 16),
        ("Heading 2", 14),
        ("Heading 3", 12),
        ("Heading 4", 12),
    ):
        style = doc.styles[style_name]
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = None
        rpr = style.element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.append(rfonts)
        rfonts.set(qn("w:eastAsia"), "黑体")
        style.font.name = "黑体"

    normal_rpr = normal.element.get_or_add_rPr()
    normal_rfonts = normal_rpr.find(qn("w:rFonts"))
    if normal_rfonts is None:
        normal_rfonts = OxmlElement("w:rFonts")
        normal_rpr.append(normal_rfonts)
    normal_rfonts.set(qn("w:eastAsia"), "宋体")
    normal.font.name = "宋体"


def build_cover(doc, meta):
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(90)
    add_run(title, str(meta.get("title", "投标文件")), bold=True, size=26, font="黑体")

    subtitle = str(meta.get("subtitle", "")).strip()
    if subtitle:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(p, subtitle, bold=True, size=18, font="黑体")

    info_rows = [
        ("项目名称", meta.get("project", "")),
        ("招标编号", meta.get("tender_no", "")),
        ("招标单位", meta.get("tenderer", "")),
        ("投标单位", meta.get("bidder", "")),
        ("日期", meta.get("date", "")),
    ]
    info_rows = [(k, v) for k, v in info_rows if str(v).strip()]
    if info_rows:
        table = doc.add_table(rows=len(info_rows), cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = "Table Grid"
        for idx, (key, value) in enumerate(info_rows):
            table.cell(idx, 0).width = Cm(3.5)
            table.cell(idx, 1).width = Cm(11)
            p0 = table.cell(idx, 0).paragraphs[0]
            p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            add_run(p0, key, bold=True, size=11)
            shade_cell(table.cell(idx, 0), "F2F2F2")
            add_run(table.cell(idx, 1).paragraphs[0], str(value), size=11)

    confidential = str(meta.get("confidentiality", "")).strip()
    if confidential:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(36)
        add_run(p, confidential, size=10)

    doc.add_page_break()


def build_toc(doc):
    heading = doc.add_paragraph()
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(heading, "目  录", bold=True, size=18, font="黑体")

    paragraph = doc.add_paragraph()
    add_field(
        paragraph,
        'TOC \\o "1-3" \\h \\z \\u',
        "打开文档后全选（Ctrl+A）并按 F9 更新目录",
    )
    doc.add_page_break()


def build_header_footer(section, meta):
    header_text = str(meta.get("header", "")).strip()
    if header_text:
        hp = section.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(hp, header_text, size=9)

    footer_text = str(meta.get("footer", DEFAULT_FOOTER))
    fp = section.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_footer_text(fp, footer_text)


def render_table(doc, block):
    caption = str(block.get("caption", "")).strip()
    if caption:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(p, caption, bold=True, size=11)

    header = [str(x) for x in block.get("header", [])]
    rows = block.get("rows", [])
    if not header:
        raise ValueError("table block requires a non-empty 'header'")

    table = doc.add_table(rows=1 + len(rows), cols=len(header))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    widths = block.get("widths") or []
    if len(widths) == len(header):
        for col_idx, width in enumerate(widths):
            table.columns[col_idx].width = Cm(float(width))

    for col_idx, label in enumerate(header):
        cell = table.cell(0, col_idx)
        shade_cell(cell, "D9E2F3")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(p, label, bold=True, size=10.5)

    for row_idx, row in enumerate(rows, start=1):
        if len(row) != len(header):
            raise ValueError(
                "table row %d has %d cells, expected %d" % (row_idx, len(row), len(header))
            )
        for col_idx, value in enumerate(row):
            add_run(table.cell(row_idx, col_idx).paragraphs[0], str(value), size=10.5)


def render_block(doc, block, base_dir):
    kind = block.get("type", "paragraph")

    if kind == "heading":
        level = int(block.get("level", 1))
        level = min(max(level, 1), 4)
        doc.add_heading(str(block.get("text", "")), level=level)

    elif kind == "paragraph":
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(24)
        add_run(p, str(block.get("text", "")))

    elif kind == "list":
        style = "List Number" if block.get("ordered") else "List Bullet"
        for item in block.get("items", []):
            p = doc.add_paragraph(style=style)
            add_run(p, str(item))

    elif kind == "table":
        render_table(doc, block)

    elif kind == "callout":
        table = doc.add_table(rows=1, cols=1)
        table.style = "Table Grid"
        cell = table.cell(0, 0)
        shade_cell(cell, "F2F2F2")
        add_run(cell.paragraphs[0], str(block.get("text", "")), size=10.5)

    elif kind == "placeholder":
        p = doc.add_paragraph()
        add_run(p, str(block.get("text", "")))

    elif kind == "image":
        path = str(block.get("path", ""))
        if not os.path.isabs(path):
            path = os.path.join(base_dir, path)
        if not os.path.isfile(path):
            raise ValueError("image not found: %s" % path)
        width = block.get("width")
        if width:
            doc.add_picture(path, width=Cm(float(width)))
        else:
            doc.add_picture(path)

    elif kind == "page_break":
        doc.add_page_break()

    else:
        raise ValueError("unknown block type: %s" % kind)


def build(input_path, output_path):
    with open(input_path, "r", encoding="utf-8") as handle:
        data = json.load(handle)

    if not isinstance(data, dict):
        raise ValueError("input JSON must be an object")

    doc = Document()
    configure_styles(doc)
    meta = data.get("meta") or {}
    section = doc.sections[0]
    build_header_footer(section, meta)

    if data.get("cover", True):
        build_cover(doc, meta)
    if data.get("toc", True):
        build_toc(doc)

    base_dir = os.path.dirname(os.path.abspath(input_path))
    for block in data.get("blocks", []):
        render_block(doc, block, base_dir)

    props = doc.core_properties
    props.title = str(meta.get("title", "投标文件"))
    props.author = str(meta.get("bidder", ""))

    output_dir = os.path.dirname(os.path.abspath(output_path))
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)
    doc.save(output_path)


def main():
    parser = argparse.ArgumentParser(description="Build a bid .docx from structured JSON.")
    parser.add_argument("input", help="Path to the input JSON file")
    parser.add_argument("output", help="Path to the output .docx file")
    args = parser.parse_args()

    try:
        build(args.input, args.output)
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        sys.stderr.write("Failed to build docx: %s\n" % exc)
        sys.exit(1)

    print("Created: %s" % os.path.abspath(args.output))


if __name__ == "__main__":
    main()
