#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
mdparse.py — 一个刚好够用的 Markdown 块级解析器。

md2docx.py 和 md2pdf.py 共用它,保证 Word 版和 PDF 版内容完全一致。

parse(text) -> list[Block]，Block 是 (kind, payload) 元组:
    ("heading",   {"level": 1..4, "text": str})
    ("para",      {"text": str})
    ("bullet",    {"level": int, "text": str, "ordered": bool, "index": int})
    ("quote",     {"lines": [str]})
    ("code",      {"lines": [str], "lang": str})
    ("table",     {"rows": [[str]]})
    ("hr",        {})
"""
import re

_TABLE_SEP = re.compile(r"^\|[\s:|-]+\|?$")
_HR = re.compile(r"^(-{3,}|\*{3,}|_{3,})$")
_HEADING = re.compile(r"^(#{1,6})\s+(.*)$")
_LIST = re.compile(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$")


def _is_ascii_word_char(ch):
    return ch.isascii() and (ch.isalnum() or ch in "),.;:!?\"'")


def join_lines(lines):
    """按 Markdown 规则把软换行拼成一段。

    英文之间要补空格,中文之间不能补——否则正文里会多出一堆空隙。
    """
    out = ""
    for part in lines:
        part = part.strip()
        if not part:
            continue
        if out and _is_ascii_word_char(out[-1]) and _is_ascii_word_char(part[0]):
            out += " "
        out += part
    return out


def split_table_row(line):
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|"):
        line = line[:-1]
    return [c.strip() for c in line.split("|")]


def parse(text):
    lines = text.split("\n")
    blocks = []
    i = 0
    ordered_counter = {}

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        # ---- 代码块 ----
        if stripped.startswith("```"):
            lang = stripped[3:].strip()
            body, i = [], i + 1
            while i < len(lines) and not lines[i].strip().startswith("```"):
                body.append(lines[i])
                i += 1
            i += 1
            blocks.append(("code", {"lines": body, "lang": lang}))
            ordered_counter.clear()
            continue

        # ---- 表格 ----
        if (
            stripped.startswith("|")
            and i + 1 < len(lines)
            and _TABLE_SEP.match(lines[i + 1].strip())
        ):
            rows = [split_table_row(stripped)]
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(split_table_row(lines[i]))
                i += 1
            width = max(len(r) for r in rows)
            rows = [r + [""] * (width - len(r)) for r in rows]
            blocks.append(("table", {"rows": rows}))
            ordered_counter.clear()
            continue

        # ---- 引用 ----
        if stripped.startswith(">"):
            body = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                body.append(lines[i].strip().lstrip(">").strip())
                i += 1
            blocks.append(("quote", {"lines": [b for b in body if b],
                                     "text": join_lines(body)}))
            ordered_counter.clear()
            continue

        # ---- 分隔线 ----
        if _HR.match(stripped):
            blocks.append(("hr", {}))
            i += 1
            ordered_counter.clear()
            continue

        # ---- 标题 ----
        m = _HEADING.match(stripped)
        if m:
            blocks.append(
                ("heading", {"level": min(len(m.group(1)), 4), "text": m.group(2).strip()})
            )
            i += 1
            ordered_counter.clear()
            continue

        # ---- 列表 ----
        m = _LIST.match(line)
        if m:
            level = min(len(m.group(1).expandtabs(4)) // 2, 2)
            ordered = m.group(2)[0].isdigit()
            if ordered:
                ordered_counter[level] = ordered_counter.get(level, 0) + 1
                idx = ordered_counter[level]
            else:
                idx = 0
            for deeper in [k for k in ordered_counter if k > level]:
                del ordered_counter[deeper]
            blocks.append(
                (
                    "bullet",
                    {
                        "level": level,
                        "text": m.group(3).strip(),
                        "ordered": ordered,
                        "index": idx,
                    },
                )
            )
            i += 1
            continue

        # ---- 空行 ----
        if not stripped:
            i += 1
            ordered_counter.clear()
            continue

        # ---- 普通段落 ----
        # 软换行属于同一段:一直吃到空行,或吃到某个块级结构的起始行为止。
        body = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i]
            nxt_s = nxt.strip()
            if not nxt_s:
                break
            if (
                nxt_s.startswith(("```", ">", "|"))
                or _HR.match(nxt_s)
                or _HEADING.match(nxt_s)
                or _LIST.match(nxt)
            ):
                break
            body.append(nxt_s)
            i += 1
        blocks.append(("para", {"text": join_lines(body)}))
        ordered_counter.clear()

    return blocks
