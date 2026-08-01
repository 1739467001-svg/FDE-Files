#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_docs.py — 一键把「给人看的」课程 Markdown 源文件批量导出成 Word + PDF。

用法:
    python3 tools/build_docs.py

读取:  给人看的-知识学习储备型人才/_源文件-markdown/*.md
输出:  给人看的-知识学习储备型人才/Word版/*.docx
       给人看的-知识学习储备型人才/PDF版/*.pdf
"""
import os
import sys
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

import md2docx  # noqa: E402
import md2pdf  # noqa: E402

HUMAN = os.path.join(ROOT, "给人看的-知识学习储备型人才")
SRC = os.path.join(HUMAN, "_源文件-markdown")
DOCX_DIR = os.path.join(HUMAN, "Word版")
PDF_DIR = os.path.join(HUMAN, "PDF版")


def audit_glyphs(names):
    """文泉驿字库缺字(典型是 emoji 和 • ✓)在 PDF 里会变成空白,导出前先报出来。"""
    try:
        import pymupdf
    except ImportError:
        return
    font = pymupdf.Font(fontbuffer=open(md2pdf.CN_TTC, "rb").read())
    missing = {}
    for name in names:
        with open(os.path.join(SRC, name), encoding="utf-8") as f:
            for ch in set(f.read()):
                if ch in "\n\r\t":
                    continue
                if not font.has_glyph(ord(ch)):
                    missing.setdefault(ch, set()).add(name)
    if missing:
        print("[警告] 以下字符在中文字库里缺字,PDF 中会显示为空白:")
        for ch, files in sorted(missing.items()):
            print(f"    {ch!r} (U+{ord(ch):04X}) 出现在:{', '.join(sorted(files))}")
        print()


def main():
    os.makedirs(DOCX_DIR, exist_ok=True)
    os.makedirs(PDF_DIR, exist_ok=True)
    names = sorted(n for n in os.listdir(SRC) if n.endswith(".md"))
    if not names:
        print(f"没有在 {SRC} 找到 .md 源文件")
        return 1

    audit_glyphs(names)

    failures = []
    for name in names:
        stem = name[:-3]
        src = os.path.join(SRC, name)
        try:
            md2docx.convert(src, os.path.join(DOCX_DIR, stem + ".docx"))
            md2pdf.convert(src, os.path.join(PDF_DIR, stem + ".pdf"))
            print(f"  [OK] {stem}")
        except Exception:
            failures.append(stem)
            print(f"  [失败] {stem}")
            traceback.print_exc()

    print(f"\n完成:{len(names) - len(failures)}/{len(names)} 份文档导出成功")
    if failures:
        print("失败清单:" + ", ".join(failures))
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
