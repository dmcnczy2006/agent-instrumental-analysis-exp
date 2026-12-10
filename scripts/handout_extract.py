# -*- coding: utf-8 -*-
"""运行时从讲义抽取某个实验的各节内容（不内置任何讲义文本）。

讲义是课程内部资料，本 skill 不保存其内容；每次用时从 config.paths.handout_txt
（或 --pdf 现场转文本）读取，按【…】标记切节。

    python scripts/handout_extract.py --list
    python scripts/handout_extract.py --exp 气相色谱
    python scripts/handout_extract.py --exp 气相色谱 --section 数据处理
    python scripts/handout_extract.py --pdf 讲义.pdf --list

注意：pdftotext 提取会丢上下标（10⁻³ → 10-3，Fe(CN)₆³⁻ → Fe(CN)6 3-），
公式和上下标必须回原 PDF 核对。
"""
from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
import tempfile

from _common import add_config_arg, load_config, resolve, resolve_tool, use_utf8_stdout

SECTION_RE = re.compile(r"^\s*【([^】]+)】\s*$")
TITLE_ANCHOR = "【实验目的】"


def read_text(cfg, pdf=None):
    if pdf:
        pdftotext = resolve_tool(cfg, "pdftotext")
        tmp = os.path.join(tempfile.gettempdir(), "handout_extract.txt")
        subprocess.run([pdftotext, "-layout", pdf, tmp], check=True)
        with open(tmp, encoding="utf-8", errors="replace") as f:
            return f.read()
    path = resolve(cfg, "handout_txt", must_exist=True)
    with open(path, encoding="utf-8", errors="replace") as f:
        return f.read()


def split_experiments(text):
    """以【实验目的】为锚切分实验，返回 [(标题, 起始行, 结束行, 全部行)]。"""
    lines = text.splitlines()
    starts = []
    for i, line in enumerate(lines):
        if line.strip() == TITLE_ANCHOR:
            title = ""
            for j in range(i - 1, max(-1, i - 8), -1):
                if lines[j].strip():
                    title = lines[j].strip()
                    break
            starts.append((title, i))
    exps = []
    for k, (title, i) in enumerate(starts):
        end = starts[k + 1][1] - 1 if k + 1 < len(starts) else len(lines)
        exps.append((title, i, end, lines))
    return exps


def sections_of(lines):
    """把一个实验块按【…】切成 {节名: [行...]}，节名之前的内容归入 '_开头'。"""
    out = {"_开头": []}
    current = "_开头"
    for line in lines:
        m = SECTION_RE.match(line)
        if m:
            current = m.group(1)
            out.setdefault(current, [])
            continue
        out.setdefault(current, []).append(line)
    return {k: v for k, v in out.items() if any(x.strip() for x in v)}


def main():
    use_utf8_stdout()
    ap = argparse.ArgumentParser(description="从讲义抽取指定实验的各节")
    add_config_arg(ap)
    ap.add_argument("--pdf", default=None, help="直接给 PDF（现场转文本）")
    ap.add_argument("--list", action="store_true", help="列出全部实验")
    ap.add_argument("--exp", default=None, help="实验标题里的关键词")
    ap.add_argument("--sections", action="store_true", help="只列出该实验的节名")
    ap.add_argument("--section", default=None, help="只输出某一节，如 数据处理")
    ap.add_argument("--out", default=None, help="写到文件")
    args = ap.parse_args()

    cfg = load_config(args.config)
    text = read_text(cfg, args.pdf)
    exps = split_experiments(text)

    if args.list or not args.exp:
        for i, (title, _, _, _) in enumerate(exps, 1):
            print("%2d. %s" % (i, title))
        return

    hits = [e for e in exps if args.exp in e[0]]
    if not hits:
        sys.exit("没有匹配 %r 的实验，先用 --list 看标题" % args.exp)
    if len(hits) > 1:
        sys.exit("关键词 %r 匹配到多个实验：%s" % (args.exp, "、".join(h[0] for h in hits)))
    title, start, end, lines = hits[0]
    secs = sections_of(lines[start - 1:end])
    names = [k for k in secs if k != "_开头"]

    if args.sections:
        print("# %s" % title)
        for k in names:
            print("  " + k)
        return

    if args.section and not any(args.section in k for k in names):
        sys.exit("%s 没有【%s】节，现有节：%s\n"
                 "（有些实验的数据处理要求写在【实验内容】里，需通读全文）"
                 % (title, args.section, "、".join(names)))

    out = ["# %s" % title]
    for name, body in secs.items():
        if args.section and args.section not in name:
            continue
        out.append("\n## %s" % name)
        out.extend(l for l in body if l.strip())
    text_out = "\n".join(out)

    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text_out)
        print("written:", args.out)
    else:
        print(text_out)


if __name__ == "__main__":
    main()
