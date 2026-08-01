#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
md2pdf.py — 把课程 Markdown 源文件渲染成中文 PDF(ReportLab)。

用法:
    python3 tools/md2pdf.py <输入.md> <输出.pdf>

中文字体使用系统自带的文泉驿正黑 (WenQuanYi Zen Hei)。
"""
import os
import re
import sys

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    BaseDocTemplate,
    Frame,
    HRFlowable,
    KeepTogether,
    PageTemplate,
    Paragraph,
    Preformatted,
    Spacer,
    Table,
    TableStyle,
)

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from mdparse import parse  # noqa: E402

# 同一个 ttc 里 0 号是正黑、1 号是等宽正黑。等宽那份同时覆盖 ASCII 和中日韩,
# 所以代码块里出现中文也不会变成空白方块。
CN_TTC = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
CN_INDEX = 0
MONO_INDEX = 1

ACCENT = colors.HexColor("#1F4E79")
ACCENT2 = colors.HexColor("#2E74B5")
LIGHT = colors.HexColor("#EEF3FA")
RULE = colors.HexColor("#C9D2DE")
CODE_BG = colors.HexColor("#F4F5F7")
CODE_FG = colors.HexColor("#A31515")
BODY = colors.HexColor("#1A1A1A")


def register_fonts():
    pdfmetrics.registerFont(TTFont("CN", CN_TTC, subfontIndex=CN_INDEX))
    # 文泉驿只有一个字重,粗体复用同一份字模,靠 ReportLab 的假粗体补偿。
    pdfmetrics.registerFont(TTFont("CN-Bold", CN_TTC, subfontIndex=CN_INDEX))
    pdfmetrics.registerFontFamily("CN", normal="CN", bold="CN-Bold",
                                  italic="CN", boldItalic="CN-Bold")
    pdfmetrics.registerFont(TTFont("Mono", CN_TTC, subfontIndex=MONO_INDEX))


def make_styles():
    base = ParagraphStyle(
        "body", fontName="CN", fontSize=10, leading=17, textColor=BODY,
        spaceAfter=5, alignment=TA_LEFT, wordWrap="CJK",
    )
    return {
        "body": base,
        "h1": ParagraphStyle("h1", parent=base, fontName="CN-Bold", fontSize=19,
                             leading=27, textColor=ACCENT, alignment=TA_CENTER,
                             spaceBefore=6, spaceAfter=12),
        "h2": ParagraphStyle("h2", parent=base, fontName="CN-Bold", fontSize=14,
                             leading=21, textColor=ACCENT2,
                             spaceBefore=14, spaceAfter=6),
        "h3": ParagraphStyle("h3", parent=base, fontName="CN-Bold", fontSize=11.5,
                             leading=18, textColor=ACCENT,
                             spaceBefore=10, spaceAfter=4),
        "h4": ParagraphStyle("h4", parent=base, fontName="CN-Bold", fontSize=10.5,
                             leading=16, textColor=colors.HexColor("#444444"),
                             spaceBefore=8, spaceAfter=3),
        "quote": ParagraphStyle("quote", parent=base, fontSize=9.8, leading=16.5,
                                leftIndent=10, textColor=colors.HexColor("#304055"),
                                borderPadding=(6, 6, 6, 8)),
        "cell": ParagraphStyle("cell", parent=base, fontSize=8.8, leading=13.5,
                               spaceAfter=0),
        "cellh": ParagraphStyle("cellh", parent=base, fontName="CN-Bold", fontSize=9,
                                leading=13.5, spaceAfter=0,
                                textColor=colors.white),
        "li": ParagraphStyle("li", parent=base, spaceAfter=3, leading=16),
    }


def esc(text):
    return (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


INLINE_RE = re.compile(r"(\*\*[^*]+\*\*|`[^`]+`|\*[^*]+\*)")


BOLD_COLOR = "#14395E"


def inline(text, bold_color=True):
    """把行内 markdown 标记转成 ReportLab 支持的迷你 HTML。

    文泉驿只有一个字重,<b> 拿不到真正的粗体字模,所以再叠一层深色让强调
    在 PDF 里看得出来。表头本身已是白字蓝底,传 bold_color=False 跳过着色。
    """
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1 (\2)", text)
    out = []
    for part in INLINE_RE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            inner = esc(part[2:-2])
            if bold_color:
                out.append(f'<b><font color="{BOLD_COLOR}">{inner}</font></b>')
            else:
                out.append(f"<b>{inner}</b>")
        elif part.startswith("`") and part.endswith("`") and len(part) > 2:
            out.append(
                f'<font face="Mono" size="8.6" color="#A31515">{esc(part[1:-1])}</font>'
            )
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            out.append(f"<i>{esc(part[1:-1])}</i>")
        else:
            out.append(esc(part))
    return "".join(out)


def wrap_code(lines, width=96):
    """代码块不会自动换行,这里做硬折行,避免超出页面被裁掉。"""
    out = []
    for ln in lines:
        ln = ln.replace("\t", "    ")
        while len(ln) > width:
            out.append(ln[:width])
            ln = "    " + ln[width:]
        out.append(ln)
    return out or [""]


def build_story(blocks, styles, avail_width):
    story = []
    for kind, p in blocks:
        if kind == "heading":
            lvl = p["level"]
            para = Paragraph(inline(p["text"]), styles[f"h{lvl}"])
            if lvl == 1:
                story += [para, HRFlowable(width="100%", thickness=1.1, color=ACCENT,
                                           spaceBefore=2, spaceAfter=12)]
            elif lvl == 2:
                story += [para, HRFlowable(width="100%", thickness=0.6, color=RULE,
                                           spaceBefore=1, spaceAfter=7)]
            else:
                story.append(para)

        elif kind == "para":
            story.append(Paragraph(inline(p["text"]), styles["body"]))

        elif kind == "bullet":
            if p["ordered"]:
                marker = f"{p['index']}."
            else:
                # 文泉驿没有 U+2022(•),这几个几何符号才是字库里真实存在的,
                # 放小一号以免比正文还抢眼。
                marker = '<font size="6.5">%s</font>' % ("●", "○", "■")[p["level"]]
            st = ParagraphStyle(
                f"li{p['level']}", parent=styles["li"],
                leftIndent=14 + 16 * p["level"], firstLineIndent=-12,
            )
            story.append(Paragraph(f"{marker}&nbsp;&nbsp;{inline(p['text'])}", st))

        elif kind == "quote":
            para = Paragraph(inline(p["text"]), styles["quote"])
            t = Table([[para]], colWidths=[avail_width])
            t.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), LIGHT),
                ("LINEBEFORE", (0, 0), (0, -1), 2.4, ACCENT2),
                ("LEFTPADDING", (0, 0), (-1, -1), 9),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]))
            story += [Spacer(1, 3), t, Spacer(1, 7)]

        elif kind == "code":
            # 带语言标注的才是真代码,用代码色;不带标注的多是清单和示意图,
            # 用中性墨色,免得整页都在喊。
            fg = CODE_FG if p["lang"] else colors.HexColor("#2B3440")
            pre = Preformatted(
                "\n".join(wrap_code(p["lines"])),
                ParagraphStyle("code", fontName="Mono", fontSize=8,
                               leading=11.5, textColor=fg),
            )
            t = Table([[pre]], colWidths=[avail_width])
            t.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), CODE_BG),
                ("LINEBEFORE", (0, 0), (0, -1), 2.0, colors.HexColor("#B7C0CE")),
                ("LEFTPADDING", (0, 0), (-1, -1), 9),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]))
            story += [Spacer(1, 3), t, Spacer(1, 8)]

        elif kind == "table":
            rows = p["rows"]
            ncol = len(rows[0])
            data = [[Paragraph(inline(c, bold_color=False), styles["cellh"])
                     for c in rows[0]]]
            for r in rows[1:]:
                data.append([Paragraph(inline(c), styles["cell"]) for c in r])
            # 按各列内容长度分配宽度,给窄列一个下限
            weights = []
            for ci in range(ncol):
                longest = max(len(r[ci]) for r in rows)
                weights.append(max(longest, 6))
            total = sum(weights)
            widths = [avail_width * w / total for w in weights]
            t = Table(data, colWidths=widths, repeatRows=1)
            style = [
                ("BACKGROUND", (0, 0), (-1, 0), ACCENT2),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B9C6D6")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
            for ri in range(1, len(data)):
                if ri % 2 == 0:
                    style.append(
                        ("BACKGROUND", (0, ri), (-1, ri), colors.HexColor("#F5F8FC"))
                    )
            t.setStyle(TableStyle(style))
            story += [Spacer(1, 4), t, Spacer(1, 9)]

        elif kind == "hr":
            story.append(HRFlowable(width="100%", thickness=0.6, color=RULE,
                                    spaceBefore=6, spaceAfter=6))
    return story


class Doc(BaseDocTemplate):
    def __init__(self, path, title, **kw):
        super().__init__(path, pagesize=A4, title=title, author="FDE 学习知识库",
                         leftMargin=2.2 * cm, rightMargin=2.2 * cm,
                         topMargin=2.0 * cm, bottomMargin=2.0 * cm, **kw)
        self.doc_title = title
        frame = Frame(self.leftMargin, self.bottomMargin,
                      self.width, self.height, id="main")
        self.addPageTemplates([PageTemplate(id="all", frames=[frame],
                                            onPage=self.decorate)])

    def decorate(self, canvas, doc):
        canvas.saveState()
        canvas.setFont("CN", 7.5)
        canvas.setFillColor(colors.HexColor("#8A94A3"))
        # 页眉
        canvas.drawString(self.leftMargin, A4[1] - 1.35 * cm, self.doc_title)
        canvas.setStrokeColor(colors.HexColor("#DCE3EC"))
        canvas.setLineWidth(0.5)
        canvas.line(self.leftMargin, A4[1] - 1.5 * cm,
                    A4[0] - self.rightMargin, A4[1] - 1.5 * cm)
        # 页脚
        canvas.line(self.leftMargin, 1.45 * cm, A4[0] - self.rightMargin, 1.45 * cm)
        canvas.drawString(self.leftMargin, 1.0 * cm, "FDE 从 0 到 1 学习知识库")
        canvas.drawRightString(A4[0] - self.rightMargin, 1.0 * cm,
                               f"第 {doc.page} 页")
        canvas.restoreState()


def convert(md_path, pdf_path):
    register_fonts()
    styles = make_styles()
    with open(md_path, encoding="utf-8") as f:
        text = f.read()
    blocks = parse(text)
    title = next((p["text"] for k, p in blocks if k == "heading" and p["level"] == 1),
                 os.path.basename(md_path))
    doc = Doc(pdf_path, title)
    story = build_story(blocks, styles, doc.width)
    doc.build(story)
    return pdf_path


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)
    print(convert(sys.argv[1], sys.argv[2]))
