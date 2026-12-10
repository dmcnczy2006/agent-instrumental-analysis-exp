# -*- coding: utf-8 -*-
"""就地改稿：按「锚点文本」定位，只动目标段落/表格，不重新生成整篇。

改前必须备份（--backup-tag 或 --no-backup 二选一），改完请用 docx_diff.py 核对。

单条操作：
    python scripts/docx_patch.py FILE --backup-tag 加极性柱 replace --anchor "原文开头" --text "新文本"
    python scripts/docx_patch.py FILE --backup-tag X delete --anchor "要删的段"
    python scripts/docx_patch.py FILE --backup-tag X insert-para --anchor "锚点" --text "新段" \
        [--template "样式模板段开头"] [--keep-next] [--bold] [--highlight]
    python scripts/docx_patch.py FILE --backup-tag X insert-table --anchor "锚点" \
        --rows-file rows.json --widths 780,1150,3900 [--caption "表6. …"] [--note "注：…"]
    python scripts/docx_patch.py FILE --backup-tag X insert-picture --anchor "锚点" \
        --image a.png --width-cm 13 --caption "图1. …"
    python scripts/docx_patch.py FILE --backup-tag X set-widths --table 6 --widths 880,1120,3727
    python scripts/docx_patch.py FILE --backup-tag X renumber [--dry-run]

多条操作一次落盘（推荐，避免多次备份）：
    python scripts/docx_patch.py FILE --backup-tag X --ops ops.json

ops.json 是操作数组，字段见本文件 OPS 说明；rows 用二维数组。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from docx.text.paragraph import Paragraph

from _common import (add_config_arg, el_text, load_config, resolve, style_cfg,
                     use_utf8_stdout)
from docx_kit import (Docx, append_runs, clean_para, cm_to_twips, rpr_of, set_child)

CAPTION_RE = re.compile(r"^\s*(图|表)\s*(\d+)\s*[\.．]")
REF_RE = re.compile(r"(图|表)\s*(\d+)")
NOTE_PREFIX = "注："


def _find_template_para(dx, prefixes, fallback=None):
    for pre in prefixes:
        try:
            return dx.find(pre)
        except KeyError:
            continue
    return fallback


def _new_para_after(dx, anchor, template=None):
    """克隆模板段骨架插到 anchor 之后，返回 w:p 元素。"""
    tpl = template if template is not None else anchor
    p = clean_para(tpl)
    anchor.addnext(p)
    return p


def op_replace(dx, op):
    p = dx.find(op["anchor"], nth=op.get("nth", 0))
    dx.replace_text(p, op["text"], bold=op.get("bold"), highlight=op.get("highlight", False))
    return "replace: %s" % op["anchor"][:30]


def op_delete(dx, op):
    p = dx.find(op["anchor"], nth=op.get("nth", 0))
    dx.delete(p)
    return "delete: %s" % op["anchor"][:30]


def op_insert_para(dx, op):
    anchor = dx.find(op["anchor"], nth=op.get("nth", 0))
    tpl = dx.find(op["template"], nth=op.get("template_nth", 0)) if op.get("template") else None
    p = dx.insert_para_after(anchor, op["text"], template=tpl,
                             keep_next=op.get("keep_next", False),
                             bold=op.get("bold", False),
                             highlight=op.get("highlight", False),
                             size_pt=op.get("size_pt"))
    return "insert-para after %s" % op["anchor"][:30]


def _caption_para(dx, anchor, text, kind, cfg):
    """在 anchor 之后插入题注段：优先克隆同类题注的样式。"""
    s = style_cfg(cfg)
    tpl = None
    for p in dx.paragraphs():
        t = el_text(p)
        if CAPTION_RE.match(t) and t.lstrip()[0] == kind:
            tpl = p
            break
    if tpl is None:
        p_el = _new_para_after(dx, anchor, anchor)
        pPr = p_el.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p_el.insert(0, pPr)
        for ch in list(pPr):
            pPr.remove(ch)
        set_child(pPr, "w:keepNext")
        set_child(pPr, "w:widowControl")
        set_child(pPr, "w:spacing", {"w:before": "60", "w:after": "40",
                                     "w:line": "240", "w:lineRule": "auto"})
        set_child(pPr, "w:jc", {"w:val": "center"})
        size = s.get("table_caption_pt", 12) if kind == "表" else s.get("figure_caption_pt", 10.5)
        append_runs(p_el, text, bold=True, size_pt=size)
        return p_el
    p_el = _new_para_after(dx, anchor, tpl)
    append_runs(p_el, text, rpr=rpr_of(tpl), bold=True)
    return p_el


def _note_para(dx, anchor, text, cfg):
    s = style_cfg(cfg)
    tpl = None
    for p in dx.paragraphs():
        if el_text(p).startswith(NOTE_PREFIX):
            tpl = p
            break
    if tpl is None:
        p_el = _new_para_after(dx, anchor, anchor)
        pPr = p_el.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p_el.insert(0, pPr)
        for ch in list(pPr):
            pPr.remove(ch)
        set_child(pPr, "w:spacing", {"w:after": "60", "w:line": "240", "w:lineRule": "auto"})
        set_child(pPr, "w:ind", {"w:firstLine": "0"})
        append_runs(p_el, text, size_pt=s.get("table_note_pt", 12))
        return p_el
    p_el = _new_para_after(dx, anchor, tpl)
    append_runs(p_el, text, rpr=rpr_of(tpl))
    return p_el


def op_insert_table(dx, op, cfg):
    anchor = dx.find(op["anchor"], nth=op.get("nth", 0))
    header = op["header"]
    rows = op["rows"]
    widths = op.get("widths")
    if not widths:
        s = style_cfg(cfg).get("page", {})
        total = s.get("width", 11906) - s.get("left", 1800) - s.get("right", 1800)
        widths = [total // len(header)] * len(header)
    tbls = dx.tables()
    idx = op.get("template_table", len(tbls))
    if not tbls:
        raise ValueError("文档里没有可作为样式模板的表格")
    new_tbl = dx.clone_table(tbls[idx - 1])
    dx.set_table(new_tbl, header, rows, widths)

    last = anchor
    if op.get("caption"):
        last = _caption_para(dx, last, op["caption"], "表", cfg)
    last.addnext(new_tbl)
    last = new_tbl
    if op.get("note"):
        _note_para(dx, last, op["note"], cfg)
    return "insert-table %d行 after %s" % (len(rows), op["anchor"][:30])


def op_insert_picture(dx, op, cfg):
    anchor = dx.find(op["anchor"], nth=op.get("nth", 0))
    p_el = _new_para_after(dx, anchor, anchor)
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_el.insert(0, pPr)
    for ch in list(pPr):
        pPr.remove(ch)
    set_child(pPr, "w:keepNext")
    set_child(pPr, "w:spacing", {"w:before": "60", "w:after": "20",
                                 "w:line": "240", "w:lineRule": "auto"})
    set_child(pPr, "w:jc", {"w:val": "center"})
    par = Paragraph(p_el, dx.doc._body)
    par.add_run().add_picture(op["image"], width=Cm(op.get("width_cm", 13.0)))
    if op.get("caption"):
        _caption_para(dx, p_el, op["caption"], "图", cfg)
    return "insert-picture after %s" % op["anchor"][:30]


def op_set_widths(dx, op):
    tbls = dx.tables()
    i = op["table"] - 1
    if i >= len(tbls):
        raise IndexError("没有第 %d 张表（共 %d 张）" % (op["table"], len(tbls)))
    dx.set_col_widths(tbls[i], op["widths"])
    return "set-widths 表%d %s" % (op["table"], op["widths"])


def op_renumber(dx, op=None, dry_run=False):
    """按题注在文档中的先后重新编号，并同步正文引用。"""
    paras = dx.paragraphs()
    caps = {"图": [], "表": []}
    for p in paras:
        m = CAPTION_RE.match(el_text(p))
        if m:
            caps[m.group(1)].append((p, int(m.group(2))))

    mapping = {"图": {}, "表": {}}
    for kind, items in caps.items():
        for new_no, (p, old_no) in enumerate(items, 1):
            mapping[kind][old_no] = new_no

    changed = 0
    for kind, items in caps.items():
        for p, old_no in items:
            new_no = mapping[kind][old_no]
            if new_no == old_no:
                continue
            text = el_text(p)
            new_text = re.sub(r"^(\s*%s\s*)\d+" % kind, lambda m: m.group(1) + str(new_no), text)
            if not dry_run:
                dx.replace_text(p, new_text, bold=True)
            changed += 1

    for p in paras:
        if CAPTION_RE.match(el_text(p)):
            continue
        for r in p.findall(qn("w:r")):
            t = r.find(qn("w:t"))
            if t is None or not t.text:
                continue
            orig = t.text

            def sub(m):
                kind, no = m.group(1), int(m.group(2))
                return m.group(0).replace(str(no), str(mapping[kind].get(no, no)), 1)

            new = REF_RE.sub(sub, orig)
            if new != orig:
                if not dry_run:
                    t.text = new
                changed += 1

    report = "renumber: " + "; ".join(
        "%s %s" % (k, {o: n for o, n in v.items() if o != n} or "无变化")
        for k, v in mapping.items())
    return report + ("（dry-run，未写入）" if dry_run else "，共改 %d 处" % changed)


OPS = {
    "replace": op_replace,
    "delete": op_delete,
    "insert-para": op_insert_para,
    "insert-table": op_insert_table,
    "insert-picture": op_insert_picture,
    "set-widths": op_set_widths,
    "renumber": op_renumber,
}


def apply_ops(dx, ops, cfg):
    logs = []
    for op in ops:
        fn = OPS[op["op"]]
        if fn in (op_insert_table, op_insert_picture):
            logs.append(fn(dx, op, cfg))
        elif fn is op_renumber:
            logs.append(fn(dx, op, op.get("dry_run", False)))
        else:
            logs.append(fn(dx, op))
    return logs


def build_ops_from_args(args):
    op = {"op": args.command}
    if args.command in ("replace", "delete"):
        op["anchor"] = args.anchor
        op["nth"] = args.nth
        if args.command == "replace":
            op["text"] = args.text
            op["bold"] = args.bold
            op["highlight"] = args.highlight
    elif args.command == "insert-para":
        op.update(anchor=args.anchor, nth=args.nth, text=args.text,
                  template=args.template, keep_next=args.keep_next,
                  bold=args.bold, highlight=args.highlight, size_pt=args.size_pt)
    elif args.command == "insert-table":
        with open(args.rows_file, encoding="utf-8") as f:
            data = json.load(f)
        header = data["header"] if isinstance(data, dict) else data[0]
        rows = data["rows"] if isinstance(data, dict) else data[1:]
        op.update(anchor=args.anchor, nth=args.nth, header=header, rows=rows,
                  widths=[int(x) for x in args.widths.split(",")] if args.widths else None,
                  caption=args.caption, note=args.note, template_table=args.template_table)
    elif args.command == "insert-picture":
        op.update(anchor=args.anchor, nth=args.nth, image=args.image,
                  width_cm=args.width_cm, caption=args.caption)
    elif args.command == "set-widths":
        op.update(table=args.table, widths=[int(x) for x in args.widths.split(",")])
    elif args.command == "renumber":
        op["dry_run"] = args.dry_run
    return [op]


def main():
    use_utf8_stdout()
    ap = argparse.ArgumentParser(description="就地改稿（改前备份，改后请跑 docx_diff.py）")
    add_config_arg(ap)
    ap.add_argument("file")
    ap.add_argument("--backup-tag", default=None, help="备份标记，生成 <原名>_备份_<标记>前.docx")
    ap.add_argument("--no-backup", action="store_true", help="明确不备份（不推荐）")
    ap.add_argument("--ops", default=None, help="操作数组 JSON 文件")
    ap.add_argument("--dry-run", action="store_true", help="只报告不落盘")

    sub = ap.add_subparsers(dest="command")
    p = sub.add_parser("replace", help="整段换文字，保留首个 run 的格式")
    p.add_argument("--anchor", required=True)
    p.add_argument("--nth", type=int, default=0)
    p.add_argument("--text", required=True)
    p.add_argument("--bold", action="store_true")
    p.add_argument("--highlight", action="store_true")

    p = sub.add_parser("delete", help="删除锚点段")
    p.add_argument("--anchor", required=True)
    p.add_argument("--nth", type=int, default=0)

    p = sub.add_parser("insert-para", help="在锚点后插入一段")
    p.add_argument("--anchor", required=True)
    p.add_argument("--nth", type=int, default=0)
    p.add_argument("--text", required=True)
    p.add_argument("--template", default=None, help="继承样式的段落锚点")
    p.add_argument("--keep-next", action="store_true")
    p.add_argument("--bold", action="store_true")
    p.add_argument("--highlight", action="store_true")
    p.add_argument("--size-pt", type=float, default=None)

    p = sub.add_parser("insert-table", help="在锚点后插入三线表（克隆现有表的样式）")
    p.add_argument("--anchor", required=True)
    p.add_argument("--nth", type=int, default=0)
    p.add_argument("--rows-file", required=True, help='{"header": [...], "rows": [[...]]}')
    p.add_argument("--widths", default=None, help="列宽 twips，逗号分隔")
    p.add_argument("--caption", default=None)
    p.add_argument("--note", default=None)
    p.add_argument("--template-table", type=int, default=None, help="克隆第几张表（默认最后一张）")

    p = sub.add_parser("insert-picture", help="在锚点后插入图片")
    p.add_argument("--anchor", required=True)
    p.add_argument("--nth", type=int, default=0)
    p.add_argument("--image", required=True)
    p.add_argument("--width-cm", type=float, default=13.0)
    p.add_argument("--caption", default=None)

    p = sub.add_parser("set-widths", help="改某张表的列宽")
    p.add_argument("--table", type=int, required=True)
    p.add_argument("--widths", required=True)

    p = sub.add_parser("renumber", help="按题注顺序重排图表编号并同步正文引用")
    p.add_argument("--dry-run", action="store_true")

    args = ap.parse_args()
    if not args.ops and not args.command:
        ap.error("需要 --ops 或一个子命令")
    if not args.backup_tag and not args.no_backup and not args.dry_run:
        ap.error("必须给 --backup-tag（或明确 --no-backup）")

    cfg = load_config(args.config)
    ops = json.load(open(args.ops, encoding="utf-8")) if args.ops else build_ops_from_args(args)

    dx = Docx(args.file, backup_tag=None if args.dry_run else args.backup_tag)
    if dx.backup:
        print("备份:", dx.backup)
    logs = apply_ops(dx, ops, cfg)
    for line in logs:
        print("  " + line)
    if args.dry_run:
        print("dry-run：未写盘")
        return
    dx.save()
    print("saved:", dx.path)
    print("下一步：python scripts/docx_diff.py <备份> %s 核对只出现预期改动" % args.file)


if __name__ == "__main__":
    main()
