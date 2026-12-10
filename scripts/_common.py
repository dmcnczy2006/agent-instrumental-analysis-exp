# -*- coding: utf-8 -*-
"""公共工具：配置加载、路径解析、docx 结构遍历、备份命名。

所有脚本都从这里取配置，默认读 skill 根目录的 config.json；
可用 --config 或环境变量 LABREPORT_CONFIG 覆盖。
"""
from __future__ import annotations

import json
import os
import shutil
import sys

from docx.oxml.ns import qn

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_CONFIG = os.path.join(SKILL_DIR, "config.json")


def load_config(path=None):
    """读取 config.json，返回带 _config_path 的 dict。"""
    path = path or os.environ.get("LABREPORT_CONFIG") or DEFAULT_CONFIG
    with open(path, encoding="utf-8") as f:
        cfg = json.load(f)
    cfg["_config_path"] = os.path.abspath(path)
    return cfg


def base_dir(cfg):
    base = cfg.get("base_dir", ".")
    if os.path.isabs(base):
        return os.path.normpath(base)
    return os.path.normpath(os.path.join(os.path.dirname(cfg["_config_path"]), base))


def resolve(cfg, key, must_exist=False):
    """把 config.paths 里的键（或直接给的路径串）解析成绝对路径。"""
    p = cfg.get("paths", {}).get(key, key)
    if not os.path.isabs(p):
        p = os.path.join(base_dir(cfg), p)
    p = os.path.normpath(p)
    if must_exist and not os.path.exists(p):
        raise FileNotFoundError(p)
    return p


def resolve_tool(cfg, key):
    """可执行文件：绝对路径或带分隔符的相对路径按文件解析，纯命令名交给 PATH。"""
    raw = cfg.get("paths", {}).get(key, key)
    if os.path.isabs(raw) or os.sep in raw or "/" in raw:
        return resolve(cfg, key)
    return raw


def style_cfg(cfg):
    return cfg.get("style", {})


# ---------------------------------------------------------------- docx 结构
def iter_blocks(body):
    """按文档顺序产出 ('p'|'tbl', element)。"""
    for ch in body.iterchildren():
        if ch.tag == qn("w:p"):
            yield "p", ch
        elif ch.tag == qn("w:tbl"):
            yield "tbl", ch


def el_text(el):
    """元素内全部 w:t 拼接（段落、表格、单元格通用）。"""
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def table_rows(tbl):
    """返回 [[cell_text, ...], ...]。"""
    rows = []
    for tr in tbl.findall(qn("w:tr")):
        rows.append([el_text(tc) for tc in tr.findall(qn("w:tc"))])
    return rows


def count_images(body):
    return len(body.findall(".//" + qn("a:blip")))


# ---------------------------------------------------------------- 备份
def backup_path(path, tag):
    """<原名>_备份_<改动>前.<ext>，与课程目录既有命名一致。"""
    d, name = os.path.split(path)
    stem, ext = os.path.splitext(name)
    return os.path.join(d, "%s_备份_%s前%s" % (stem, tag, ext))


def make_backup(path, tag):
    dst = backup_path(path, tag)
    shutil.copy2(path, dst)
    return dst


# ---------------------------------------------------------------- CLI
def use_utf8_stdout():
    """Windows 控制台默认 GBK，中文输出会炸。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def add_config_arg(parser):
    parser.add_argument("--config", default=None, help="config.json 路径（默认 skill 根目录）")
    return parser
