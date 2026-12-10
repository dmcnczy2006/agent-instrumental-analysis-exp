# -*- coding: utf-8 -*-
"""估算真实分页：去掉 w:docGrid → LibreOffice 转 PDF → pdftoppm 出图。

带 docGrid 时 LibreOffice 会把行距翻倍，必须先去掉网格才接近 Word 的实际分页。
脚本只在输出目录写临时文件，不改原 docx。

用法：
    python scripts/page_preview.py FILE.docx                # 只报页数与末页内容
    python scripts/page_preview.py FILE.docx --png          # 同时导出每页 PNG
    python scripts/page_preview.py FILE.docx --outdir render/check --dpi 150
"""
from __future__ import annotations

import argparse
import os
import pathlib
import shutil
import subprocess
import sys
import tempfile

from docx import Document
from docx.oxml.ns import qn

from _common import add_config_arg, load_config, resolve, resolve_tool, use_utf8_stdout


def strip_grid(src, dst):
    doc = Document(src)
    body = doc.element.body
    grids = list(body.iter(qn("w:docGrid")))
    for g in grids:
        g.getparent().remove(g)
    doc.save(dst)
    return len(grids)


def convert(soffice, src, outdir, profile):
    cmd = [soffice, "--headless", "--norestore",
           "-env:UserInstallation=" + pathlib.Path(profile).as_uri(),
           "--convert-to", "pdf", "--outdir", outdir, src]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + ".pdf")
    if not os.path.exists(pdf):
        raise RuntimeError("LibreOffice 转换失败：%s %s" % (res.stdout, res.stderr))
    return pdf


def render_png(pdftoppm, pdf, outdir, dpi):
    prefix = os.path.join(outdir, os.path.splitext(os.path.basename(pdf))[0])
    subprocess.run([pdftoppm, "-r", str(dpi), "-png", pdf, prefix],
                   capture_output=True, timeout=300)
    return sorted(f for f in os.listdir(outdir)
                  if f.startswith(os.path.basename(prefix)) and f.endswith(".png"))


def page_text(pdftotext, pdf, page):
    res = subprocess.run([pdftotext, "-f", str(page), "-l", str(page), "-layout", pdf, "-"],
                         capture_output=True, text=True, encoding="utf-8", errors="replace")
    return res.stdout


def main():
    use_utf8_stdout()
    ap = argparse.ArgumentParser(description="去 docGrid 后用 LibreOffice 估算分页")
    add_config_arg(ap)
    ap.add_argument("file")
    ap.add_argument("--outdir", default=None, help="临时文件目录（默认 config.paths.render_dir）")
    ap.add_argument("--dpi", type=int, default=110)
    ap.add_argument("--png", action="store_true", help="导出每页 PNG")
    ap.add_argument("--keep", action="store_true", help="保留去网格副本与 PDF")
    args = ap.parse_args()

    cfg = load_config(args.config)
    soffice = resolve(cfg, "soffice")
    if not os.path.exists(soffice):
        sys.exit("找不到 LibreOffice：%s（改 config.paths.soffice）" % soffice)
    pdftoppm = resolve_tool(cfg, "pdftoppm")
    pdftotext = resolve_tool(cfg, "pdftotext")

    outdir = args.outdir or resolve(cfg, "render_dir")
    outdir = os.path.join(outdir, "page_preview")
    os.makedirs(outdir, exist_ok=True)

    src = os.path.abspath(args.file)
    stem = os.path.splitext(os.path.basename(src))[0]
    tmp_docx = os.path.join(outdir, stem + "_nogrid.docx")
    n = strip_grid(src, tmp_docx)

    profile = tempfile.mkdtemp(prefix="lo_profile_", dir=outdir)
    try:
        pdf = convert(soffice, tmp_docx, outdir, profile)
        pages = render_png(pdftoppm, pdf, outdir, args.dpi)
        print("去掉 docGrid: %d 处" % n)
        print("页数: %d" % len(pages))
        last = page_text(pdftotext, pdf, len(pages))
        lines = [l for l in last.splitlines() if l.strip()]
        print("末页非空行数: %d" % len(lines))
        if len(lines) <= 2:
            print("[!] 末页只剩 %d 行，可能是孤页" % len(lines))
        print("--- 末页文本 ---")
        print(last.strip()[:800])
        if args.png:
            for f in pages:
                print("png:", os.path.join(outdir, f))
        if args.keep:
            print("kept:", tmp_docx, pdf)
    finally:
        shutil.rmtree(profile, ignore_errors=True)
        if not args.keep:
            for f in (tmp_docx,):
                if os.path.exists(f):
                    os.remove(f)


if __name__ == "__main__":
    main()
