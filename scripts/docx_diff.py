# -*- coding: utf-8 -*-
"""比较改动前后两个 docx，确认只出现预期改动（只读）。

用法：
    python scripts/docx_diff.py OLD.docx NEW.docx [--out diff.txt] [--context 1]
"""
from __future__ import annotations

import argparse
import difflib
import sys

from docx import Document
from docx.oxml.ns import qn

from _common import (add_config_arg, count_images, el_text, iter_blocks, load_config,
                     table_rows, use_utf8_stdout)


def snapshot(path):
    doc = Document(path)
    body = doc.element.body
    items = []
    for kind, el in iter_blocks(body):
        if kind == "p":
            items.append(el_text(el))
        else:
            rows = table_rows(el)
            items.append("[[TABLE %d行]] %s" % (len(rows), " | ".join(rows[0]) if rows else ""))
            for r in rows[1:]:
                items.append("    | " + " | ".join(r))
    stats = {
        "paragraphs": sum(1 for k, _ in iter_blocks(body) if k == "p"),
        "tables": sum(1 for k, _ in iter_blocks(body) if k == "tbl"),
        "images": count_images(body),
    }
    return items, stats


def main():
    use_utf8_stdout()
    ap = argparse.ArgumentParser(description="两个 docx 的文本 diff 与结构计数对比")
    add_config_arg(ap)
    ap.add_argument("old")
    ap.add_argument("new")
    ap.add_argument("--out", default=None, help="把结果写到文件")
    ap.add_argument("--context", type=int, default=1)
    args = ap.parse_args()

    load_config(args.config)
    a, sa = snapshot(args.old)
    b, sb = snapshot(args.new)

    lines = ["--- %s" % args.old, "+++ %s" % args.new]
    lines += list(difflib.unified_diff(a, b, lineterm="", n=args.context))
    lines.append("")
    lines.append("统计: " + "  ".join("%s %d→%d" % (k, sa[k], sb[k]) for k in sa))

    text = "\n".join(lines)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
        print("diff written:", args.out)
    print(text)
    changed = any(l.startswith(("+", "-")) and not l.startswith(("+++", "---")) for l in lines)
    sys.exit(0 if changed else 0)


if __name__ == "__main__":
    main()
