#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
md2docx.py — 把课程 Markdown 源文件转换成排版规整的 Word (.docx)。

用法:
    python3 tools/md2docx.py <输入.md> <输出.docx>

支持的 Markdown 子集:
    # / ## / ### / ####  标题
    - / * / +            无序列表(支持缩进嵌套)
    1.                   有序列表
    >                    引用块
    ```lang ... ```      代码块
    | a | b |            表格
    ---                  分隔线
    **粗体** *斜体* `行内代码`
"""
import os
import re
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Cm

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from mdparse import parse  # noqa: E402

CN_FONT = "WenQuanYi Zen Hei"
EN_FONT = "DejaVu Sans"
# 等宽字体也选中文字体族,保证代码块里的中文注释不会缺字。
MONO_FONT = "WenQuanYi Zen Hei Mono"

ACCENT = RGBColor(0x1F, 0x4E, 0x79)      # 深蓝:一级标题
ACCENT2 = RGBColor(0x2E, 0x74, 0xB5)     # 中蓝:二级标题
GREY = RGBColor(0x59, 0x59, 0x59)
CODE_FG = RGBColor(0xA3, 0x15, 0x15)


def _set_run_font(run, cn=CN_FONT, en=EN_FONT):
    """python-docx 不会自动设置东亚字体,必须手动写 w:eastAsia。"""
    run.font.name = en
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), en)
    rfonts.set(qn("w:hAnsi"), en)
    rfonts.set(qn("w:eastAsia"), cn)


# OOXML 对子元素顺序有强制要求,顺序错了 Word/LibreOffice 会直接拒绝加载文件。
# 这里记录 w:pPr 与 w:tcPr 中我们要插入的元素之后允许出现的兄弟节点。
_PPR_AFTER_PBDR = ("w:shd", "w:tabs", "w:spacing", "w:ind", "w:jc", "w:rPr", "w:sectPr")
_PPR_AFTER_SHD = ("w:tabs", "w:spacing", "w:ind", "w:jc", "w:rPr", "w:sectPr")
_TCPR_AFTER_SHD = ("w:noWrap", "w:tcMar", "w:textDirection", "w:vAlign", "w:hideMark")


def _shade(element, hex_color, successors=_PPR_AFTER_SHD):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    element.insert_element_before(shd, *successors)


def _shade_cell(cell, hex_color):
    _shade(cell._tc.get_or_add_tcPr(), hex_color, successors=_TCPR_AFTER_SHD)


def _para_border(paragraph, side="left", color="2E74B5", size=18):
    ppr = paragraph._p.get_or_add_pPr()
    borders = ppr.find(qn("w:pBdr"))
    if borders is None:
        borders = OxmlElement("w:pBdr")
        ppr.insert_element_before(borders, *_PPR_AFTER_PBDR)
    b = OxmlElement(f"w:{side}")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), str(size))
    b.set(qn("w:space"), "8")
    b.set(qn("w:color"), color)
    borders.append(b)


INLINE_RE = re.compile(r"(\*\*[^*]+\*\*|`[^`]+`|\*[^*]+\*)")


def add_inline(paragraph, text, size=10.5, base_bold=False, color=None):
    """把一行含行内标记的文本写入段落。"""
    # 去掉 markdown 链接语法,保留 "文字 (url)"
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1 (\2)", text)
    for part in INLINE_RE.split(text):
        if not part:
            continue
        bold, italic, mono = base_bold, False, False
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            part, bold = part[2:-2], True
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            part, mono = part[1:-1], True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            part, italic = part[1:-1], True
        run = paragraph.add_run(part)
        run.bold = bold
        run.italic = italic
        run.font.size = Pt(size)
        if mono:
            _set_run_font(run, cn=CN_FONT, en=MONO_FONT)
            run.font.color.rgb = CODE_FG
        else:
            _set_run_font(run)
            if color is not None:
                run.font.color.rgb = color
    return paragraph


def new_doc():
    doc = Document()
    sec = doc.sections[0]
    sec.left_margin = Cm(2.4)
    sec.right_margin = Cm(2.4)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.2)

    style = doc.styles["Normal"]
    style.font.size = Pt(10.5)
    style.font.name = EN_FONT
    style.element.rPr.rFonts.set(qn("w:eastAsia"), CN_FONT)
    style.paragraph_format.space_after = Pt(6)
    style.paragraph_format.line_spacing = 1.4
    return doc


def add_heading(doc, text, level):
    sizes = {1: 20, 2: 15, 3: 12.5, 4: 11}
    colors = {1: ACCENT, 2: ACCENT2, 3: ACCENT, 4: GREY}
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt({1: 18, 2: 14, 3: 10, 4: 8}[level])
    pf.space_after = Pt({1: 10, 2: 6, 3: 4, 4: 3}[level])
    pf.keep_with_next = True
    if level == 1:
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_inline(p, text, size=sizes[level], base_bold=True, color=colors[level])
    if level == 2:
        _para_border(p, "bottom", "D0D7E5", 6)
    return p


def add_code_block(doc, lines, lang=""):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Cm(0.5)
    pf.space_before = Pt(4)
    pf.space_after = Pt(8)
    pf.line_spacing = 1.15
    _shade(p._p.get_or_add_pPr(), "F4F5F7")
    _para_border(p, "left", "B7C0CE", 12)
    body = "\n".join(lines) if lines else ""
    run = p.add_run(body)
    run.font.size = Pt(9)
    # 带语言标注的才是真代码,用代码色;不带标注的多是清单和示意图,用中性墨色。
    run.font.color.rgb = CODE_FG if lang else RGBColor(0x2B, 0x34, 0x40)
    _set_run_font(run, cn=CN_FONT, en=MONO_FONT)
    return p


def add_quote(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Cm(0.5)
    pf.space_before = Pt(4)
    pf.space_after = Pt(8)
    _shade(p._p.get_or_add_pPr(), "EEF3FA")
    _para_border(p, "left", "2E74B5", 18)
    add_inline(p, text, size=10.5, color=RGBColor(0x30, 0x40, 0x55))
    return p


def add_table(doc, rows):
    header, body = rows[0], rows[1:]
    table = doc.add_table(rows=1, cols=len(header))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = table.rows[0].cells
    for i, cell_text in enumerate(header):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        p.paragraph_format.space_after = Pt(2)
        add_inline(p, cell_text, size=10, base_bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        _shade_cell(hdr[i], "2E74B5")
    for r_i, row in enumerate(body):
        cells = table.add_row().cells
        for i in range(len(header)):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            add_inline(p, row[i] if i < len(row) else "", size=9.5)
            if r_i % 2 == 1:
                _shade_cell(cells[i], "F5F8FC")
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def convert(md_path, docx_path):
    with open(md_path, encoding="utf-8") as f:
        blocks = parse(f.read())

    doc = new_doc()
    for kind, payload in blocks:
        if kind == "heading":
            add_heading(doc, payload["text"], payload["level"])

        elif kind == "para":
            p = doc.add_paragraph()
            add_inline(p, payload["text"])

        elif kind == "bullet":
            level = payload["level"]
            style = "List Number" if payload["ordered"] else "List Bullet"
            if level > 0:
                style = f"{style} {level + 1}"
            try:
                p = doc.add_paragraph(style=style)
            except KeyError:
                p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.left_indent = Cm(0.75 + 0.6 * level)
            add_inline(p, payload["text"])

        elif kind == "quote":
            add_quote(doc, payload["text"])

        elif kind == "code":
            add_code_block(doc, payload["lines"], payload["lang"])

        elif kind == "table":
            add_table(doc, payload["rows"])

        elif kind == "hr":
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            _para_border(p, "bottom", "C9D2DE", 6)

    doc.save(docx_path)
    return docx_path


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)
    print(convert(sys.argv[1], sys.argv[2]))
