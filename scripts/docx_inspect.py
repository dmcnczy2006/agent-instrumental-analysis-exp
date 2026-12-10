# -*- coding: utf-8 -*-
"""查看 docx 结构，并做交稿前检查（只读，不改文件）。

用法：
    python scripts/docx_inspect.py FILE                 # 概览 + 全部块清单
    python scripts/docx_inspect.py FILE --grep 极性柱     # 只列含该文本的段落
    python scripts/docx_inspect.py FILE --para 12 13     # 展开某几段的 run 属性
    python scripts/docx_inspect.py FILE --tables         # 列出表格维度与表头
    python scripts/docx_inspect.py FILE --check --final  # 交稿检查（最终报告九部分）
    python scripts/docx_inspect.py FILE --check --pre    # 交稿检查（预习报告五部分）
"""
from __future__ import annotations

import argparse
import re
import sys

from docx import Document
from docx.oxml.ns import qn

from _common import (add_config_arg, count_images, el_text, iter_blocks, load_config,
                     table_rows, use_utf8_stdout)

CAPTION_RE = re.compile(r"^\s*(图|表)\s*(\d+)\s*[\.．]")
REF_RE = re.compile(r"(图|表)\s*(\d+)")


def style_id(p_el):
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        return None
    ps = pPr.find(qn("w:pStyle"))
    return ps.get(qn("w:val")) if ps is not None else None


def numpr(p_el):
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        return None
    numPr = pPr.find(qn("w:numPr"))
    if numPr is None:
        return None
    ilvl = numPr.find(qn("w:ilvl"))
    nid = numPr.find(qn("w:numId"))
    return (ilvl.get(qn("w:val")) if ilvl is not None else None,
            nid.get(qn("w:val")) if nid is not None else None)


def blocks_of(doc):
    return list(iter_blocks(doc.element.body))


def overview(doc, path):
    body = doc.element.body
    blocks = blocks_of(doc)
    n_p = sum(1 for k, _ in blocks if k == "p")
    n_t = sum(1 for k, _ in blocks if k == "tbl")
    print("file:", path)
    print("paragraphs: %d  tables: %d  images: %d" % (n_p, n_t, count_images(body)))


def list_blocks(doc, pattern=None):
    p_i = t_i = 0
    for kind, el in blocks_of(doc):
        if kind == "p":
            text = el_text(el)
            if pattern is None or pattern in text:
                num = numpr(el)
                tag = ("a9" if style_id(el) == "a9" else (style_id(el) or "--"))
                extra = (" num=%s/%s" % num) if num else ""
                print("[p%03d] %-4s%s %s" % (p_i, tag, extra, text[:90]))
            p_i += 1
        else:
            rows = table_rows(el)
            head = " | ".join(rows[0]) if rows else ""
            print("[t%02d] %d行×%d列  表头: %s" % (t_i, max(len(rows) - 1, 0),
                                                len(rows[0]) if rows else 0, head[:80]))
            t_i += 1


def dump_paras(doc, indexes):
    paras = [el for k, el in blocks_of(doc) if k == "p"]
    for i in indexes:
        if i >= len(paras):
            print("p%03d 不存在" % i)
            continue
        p = paras[i]
        print("=== p%03d  style=%s num=%s" % (i, style_id(p), numpr(p)))
        pPr = p.find(qn("w:pPr"))
        if pPr is not None:
            print("    pPr:", [c.tag.split("}")[1] for c in pPr])
        for r in p.findall(qn("w:r")):
            rPr = r.find(qn("w:rPr"))
            tags = [c.tag.split("}")[1] for c in rPr] if rPr is not None else []
            print("    run %s :: %r" % (tags, el_text(r)))


def list_tables(doc):
    for i, (kind, el) in enumerate([b for b in blocks_of(doc) if b[0] == "tbl"]):
        rows = table_rows(el)
        print("=== 表%d  %d 数据行 × %d 列" % (i + 1, max(len(rows) - 1, 0),
                                            len(rows[0]) if rows else 0))
        for r in rows[:3]:
            print("    ", " | ".join(x[:24] for x in r))


def check(doc, cfg, final):
    body = doc.element.body
    blocks = blocks_of(doc)
    paras = [el for k, el in blocks if k == "p"]
    texts = [el_text(p) for p in paras]
    full = "\n".join(texts)
    problems = []

    print("== 残留标记 ==")
    for marker in cfg.get("check", {}).get("residual_markers", []):
        n = full.count(marker)
        print("  %-6r %d" % (marker, n))
        if n:
            problems.append("残留标记 %r ×%d" % (marker, n))

    key = "required_sections_final" if final else "required_sections_pre"
    need = cfg.get("check", {}).get(key, [])
    print("== 必需章节（%s）==" % ("最终报告" if final else "预习报告"))
    for sec in need:
        ok = any(t.strip().startswith(sec) for t in texts)
        print("  %s %s" % ("OK " if ok else "缺失", sec))
        if not ok:
            problems.append("缺章节 %s" % sec)

    print("== 图表编号 ==")
    caps = {"图": [], "表": []}
    for i, t in enumerate(texts):
        m = CAPTION_RE.match(t)
        if m:
            caps[m.group(1)].append((int(m.group(2)), i, t.strip()[:40]))
    for kind in ("图", "表"):
        nums = [n for n, _, _ in caps[kind]]
        if not nums:
            print("  %s：无题注" % kind)
            continue
        contiguous = nums == list(range(1, len(nums) + 1))
        print("  %s题注: %s  %s" % (kind, nums, "连续" if contiguous else "不连续/重复"))
        if not contiguous:
            problems.append("%s题注编号不连续: %s" % (kind, nums))
        for n, i, t in caps[kind]:
            print("      p%03d  %s" % (i, t))

    print("== 正文首次引用顺序 ==")
    for kind in ("图", "表"):
        first = {}
        for i, t in enumerate(texts):
            if CAPTION_RE.match(t):
                continue
            for m in REF_RE.finditer(t):
                if m.group(1) == kind and int(m.group(2)) not in first:
                    first[int(m.group(2))] = i
        if not first:
            continue
        order = sorted(first, key=lambda n: first[n])
        expect = sorted(order)
        flag = "与题注顺序一致" if order == expect else "引用顺序与编号顺序不一致"
        print("  %s 首次引用顺序: %s  %s" % (kind, order, flag))
        if order != expect:
            problems.append("%s 首次引用顺序 %s 与编号顺序不符" % (kind, order))

    print("== 统计 ==")
    print("  段落 %d  表格 %d  图片 %d" % (len(paras), sum(1 for k, _ in blocks if k == "tbl"),
                                        count_images(body)))

    print("== 结论 ==")
    if problems:
        for p in problems:
            print("  [!] " + p)
        return 1
    print("  未发现问题")
    return 0


def main():
    use_utf8_stdout()
    ap = argparse.ArgumentParser(description="查看 docx 结构并做交稿检查（只读）")
    add_config_arg(ap)
    ap.add_argument("file")
    ap.add_argument("--grep", default=None, help="只列包含该文本的段落")
    ap.add_argument("--para", type=int, nargs="*", default=None, help="展开这些段落序号的 run 属性")
    ap.add_argument("--tables", action="store_true", help="列出表格")
    ap.add_argument("--check", action="store_true", help="交稿检查")
    ap.add_argument("--final", action="store_true", help="按最终报告九部分检查")
    ap.add_argument("--pre", action="store_true", help="按预习报告五部分检查")
    args = ap.parse_args()

    cfg = load_config(args.config)
    doc = Document(args.file)

    if args.check:
        sys.exit(check(doc, cfg, final=not args.pre))
    overview(doc, args.file)
    if args.para:
        dump_paras(doc, args.para)
    elif args.tables:
        list_tables(doc)
    else:
        list_blocks(doc, args.grep)


if __name__ == "__main__":
    main()
