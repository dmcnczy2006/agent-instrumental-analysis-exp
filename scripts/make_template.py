# -*- coding: utf-8 -*-
"""生成 skill 自带的示例母版 assets/report_template.docx。

默认从零生成一个最小 docx：页面设置、正文/标题/列表/表格样式、两级编号、
页脚居中页码，正文全部是占位符，不含任何真实报告内容。
加 --from-master 可改为「复制现有母版并清空正文」，样式与编号完全沿用原文件。

用法：
    python scripts/make_template.py                      # 写到 config.paths.template_docx
    python scripts/make_template.py --out some.docx
    python scripts/make_template.py --from-master E14OCT.docx --out tpl.docx
"""
from __future__ import annotations

import argparse
import os

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from _common import add_config_arg, load_config, resolve, style_cfg, use_utf8_stdout
from docx_kit import Builder, add_num, clear_body, cm_to_twips

LVL_FMT = ["decimal", "decimal", "lowerRoman", "decimal", "lowerLetter",
           "lowerRoman", "decimal", "lowerLetter", "lowerRoman"]
LVL_TEXT = ["%1.", "%2)", "%3.", "%4.", "%5)", "%6.", "%7.", "%8)", "%9."]
LVL_IND = [(420, 420), (800, 440)] + [(1080 + 220 * i, 440) for i in range(7)]


def setup_page(doc, s):
    pg = s.get("page", {})
    sectPr = doc.sections[0]._sectPr
    set_el(sectPr, "w:pgSz", {"w:w": pg.get("width", 11906), "w:h": pg.get("height", 16838)})
    set_el(sectPr, "w:pgMar", {
        "w:top": pg.get("top", 1440), "w:right": pg.get("right", 1800),
        "w:bottom": pg.get("bottom", 1440), "w:left": pg.get("left", 1800),
        "w:header": pg.get("header", 851), "w:footer": pg.get("footer", 992),
        "w:gutter": 0,
    })
    set_el(sectPr, "w:docGrid", {"w:type": "lines",
                                 "w:linePitch": pg.get("doc_grid_line_pitch", 326)})


SECTPR_ORDER = ["w:headerReference", "w:footerReference", "w:footnotePr",
                "w:endnotePr", "w:type", "w:pgSz", "w:pgMar", "w:paperSrc",
                "w:pgBorders", "w:lnNumType", "w:pgNumType", "w:cols",
                "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg",
                "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid",
                "w:printerSettings", "w:sectPrChange"]


def set_el(parent, tag, attrs):
    old = parent.find(qn(tag))
    if old is not None:
        parent.remove(old)
    el = OxmlElement(tag)
    for k, v in attrs.items():
        el.set(qn(k), str(v))
    name = "w:" + tag.split("}")[1] if "}" in tag else tag
    idx = SECTPR_ORDER.index(name)
    for child in parent:
        cname = "w:" + child.tag.split("}")[1]
        if cname in SECTPR_ORDER and SECTPR_ORDER.index(cname) > idx:
            child.addprevious(el)
            return el
    parent.append(el)
    return el


def ensure_style(styles_el, style_id, name, style_type, based_on=None):
    for s in styles_el.findall(qn("w:style")):
        if s.get(qn("w:styleId")) == style_id:
            return s
    s = OxmlElement("w:style")
    s.set(qn("w:type"), style_type)
    s.set(qn("w:styleId"), style_id)
    n = OxmlElement("w:name")
    n.set(qn("w:val"), name)
    s.append(n)
    if based_on:
        b = OxmlElement("w:basedOn")
        b.set(qn("w:val"), based_on)
        s.append(b)
    styles_el.append(s)
    return s


def child(parent, tag, attrs=None):
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        parent.append(el)
    for k, v in (attrs or {}).items():
        el.set(qn(k), str(v))
    return el


def setup_styles(doc, s):
    styles_el = doc.styles.element
    half = str(int(round(s.get("body_pt", 12) * 2)))

    normal = None
    for st in styles_el.findall(qn("w:style")):
        if st.get(qn("w:styleId")) == "Normal":
            normal = st
            break
    if normal is not None:
        pPr = child(normal, "w:pPr")
        child(pPr, "w:jc", {"w:val": "both"})
        child(pPr, "w:widowControl", {"w:val": "0"})
        rPr = child(normal, "w:rPr")
        child(rPr, "w:rFonts", {"w:ascii": s.get("font_ascii", "Times New Roman"),
                                "w:hAnsi": s.get("font_ascii", "Times New Roman"),
                                "w:eastAsia": s.get("font_east_asia", "宋体")})
        child(rPr, "w:sz", {"w:val": half})
        child(rPr, "w:szCs", {"w:val": half})

    title = ensure_style(styles_el, s.get("title_style_id", "a3"), "报告标题",
                         "paragraph", based_on="Normal")
    pPr = child(title, "w:pPr")
    child(pPr, "w:spacing", {"w:after": "80", "w:line": "240", "w:lineRule": "auto"})
    child(pPr, "w:jc", {"w:val": "center"})
    rPr = child(title, "w:rPr")
    child(rPr, "w:b")
    child(rPr, "w:sz", {"w:val": str(int(round(s.get("title_pt", 16) * 2)))})
    child(rPr, "w:szCs", {"w:val": str(int(round(s.get("title_pt", 16) * 2)))})

    lst = ensure_style(styles_el, s.get("list_style_id", "a9"), "报告列表",
                       "paragraph", based_on="Normal")
    pPr = child(lst, "w:pPr")
    child(pPr, "w:ind", {"w:left": "720"})
    child(pPr, "w:contextualSpacing")

    tbl = ensure_style(styles_el, s.get("table_style_id", "a1"), "报告表格", "table")
    tblPr = child(tbl, "w:tblPr")
    child(tblPr, "w:tblInd", {"w:w": "0", "w:type": "dxa"})
    mar = child(tblPr, "w:tblCellMar")
    for edge, w in (("top", 0), ("left", 108), ("bottom", 0), ("right", 108)):
        child(mar, "w:" + edge, {"w:w": str(w), "w:type": "dxa"})


def setup_numbering(doc, s):
    numbering = doc.part.numbering_part.element
    aid = str(s.get("numbering_abstract_id", 5))
    for a in numbering.findall(qn("w:abstractNum")):
        if a.get(qn("w:abstractNumId")) == aid:
            numbering.remove(a)
    abs_el = OxmlElement("w:abstractNum")
    abs_el.set(qn("w:abstractNumId"), aid)
    mlt = OxmlElement("w:multiLevelType")
    mlt.set(qn("w:val"), "multilevel")
    abs_el.append(mlt)
    for i in range(9):
        lvl = OxmlElement("w:lvl")
        lvl.set(qn("w:ilvl"), str(i))
        for tag, attrs in (("w:start", {"w:val": "1"}),
                           ("w:numFmt", {"w:val": LVL_FMT[i]}),
                           ("w:lvlText", {"w:val": LVL_TEXT[i]}),
                           ("w:lvlJc", {"w:val": "left"})):
            el = OxmlElement(tag)
            for k, v in attrs.items():
                el.set(qn(k), v)
            lvl.append(el)
        pPr = OxmlElement("w:pPr")
        ind = OxmlElement("w:ind")
        ind.set(qn("w:left"), str(LVL_IND[i][0]))
        ind.set(qn("w:hanging"), str(LVL_IND[i][1]))
        pPr.append(ind)
        lvl.append(pPr)
        abs_el.append(lvl)
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abs_el)
    else:
        numbering.append(abs_el)
    add_num(doc, int(aid))


def setup_footer(doc):
    footer = doc.sections[0].footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    pPr = p._p.get_or_add_pPr()
    jc = pPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        pPr.append(jc)
    jc.set(qn("w:val"), "center")
    for tag, attrs, text in (("w:fldChar", {"w:fldCharType": "begin"}, None),
                             ("w:instrText", None, "PAGE   \\* MERGEFORMAT"),
                             ("w:fldChar", {"w:fldCharType": "separate"}, None),
                             ("w:t", None, "1"),
                             ("w:fldChar", {"w:fldCharType": "end"}, None)):
        r = OxmlElement("w:r")
        el = OxmlElement(tag)
        for k, v in (attrs or {}).items():
            el.set(qn(k), v)
        if text is not None:
            el.set(qn("xml:space"), "preserve")
            el.text = text
        r.append(el)
        p._p.append(r)


def write_placeholders(doc, cfg):
    s = style_cfg(cfg)
    b = Builder(doc, cfg)
    aid = int(s.get("numbering_abstract_id", 5))
    num_obj = add_num(doc, aid)
    num_principle = add_num(doc, aid)
    num_content = add_num(doc, aid)
    num_q = add_num(doc, aid)
    num_sub = add_num(doc, aid)

    author = cfg.get("author", {})
    who = ("%s %s" % (author.get("student_id", ""), author.get("name", ""))).strip()
    b.title("【实验名称】")
    b.centered(who or "【学号 姓名】")
    b.centered("【实验日期】", after=80)

    b.section("【实验目的】")
    b.item("【逐字照抄讲义【实验目的】，不改写、不合并、不调序】", num_obj)
    b.item("【第二条】", num_obj, keep=False, after=40)

    b.section("【实验原理】")
    b.item("【小标题 1】", num_principle)
    b.para("【原理正文，100~200 字，只留核心公式与关键条件】。占位示例："
           "物理量斜体 *E*、*i*、*c*，上下标如 *i*_{p}、*E*_{pa}、10^{-3}，"
           "化学式 K_{3}Fe(CN)_{6}、LaF_{3}，电荷 F^{-}、Al^{3+}。"
           "Sample text for Latin font check: Times New Roman 12 pt.")
    b.formula("*E* = *E*^{0} + (RT/*z*F) ln *a*")
    b.para("式中，*R* 为气体常数，*T* 为热力学温度，*z* 为电子转移数，*F* 为法拉第常数。")

    b.section("【仪器和试剂】")
    b.para("仪器：【仪器型号与关键部件】。试剂：【浓度、配方、称样量照抄讲义】。")

    b.section("【实验内容】")
    b.item("【小节 1】", num_content)
    b.sub("【步骤，实际参数写成实际值】", num_sub)
    b.sub("【步骤】", num_sub, keep=True)

    b.section("【数据处理】")
    b.para("【开头先写实际条件：日期/室温、称样量、标准溶液配制、仪器型号与参数、"
           "平行样份数、数据文件来源】。结果见表1。")
    b.table(
        header=["量/单位", "测定值", "平均值", "RSD/%"],
        rows=[["【项目 1】", "0.000", "0.000", "0.0"],
              ["【项目 2】", "0.000", "0.000", "0.0"]],
        widths=[cm_to_twips(4.5), cm_to_twips(3.5), cm_to_twips(3.5), cm_to_twips(3.0)],
        caption="表1. 【表题写在表上方，小四加粗居中】",
        note="注：【组别、温度、单位、取绝对值等说明】",
    )

    b.section("【结果与讨论】")
    b.para("【先给现象/数据，再给原因，再给证据，最后给改进或边界】。")

    b.section("【结论】")
    b.para("【第一段核心定量结果，第二段方法评价与局限】。")

    b.section("【预习思考题】")
    b.item("【讲义原题】", num_q)
    b.answer("答：【答案】。")

    b.section("【课后思考题】")
    b.item("【讲义原题】", num_q)
    b.answer("答：【答案】。")


def build(cfg, out_path, from_master=None):
    if from_master:
        doc = Document(from_master)
        clear_body(doc)
    else:
        doc = Document()
        s = style_cfg(cfg)
        setup_page(doc, s)
        setup_styles(doc, s)
        setup_numbering(doc, s)
        setup_footer(doc)
        clear_body(doc)
    write_placeholders(doc, cfg)
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)
    return out_path


def main():
    use_utf8_stdout()
    ap = argparse.ArgumentParser(description="生成示例母版 docx")
    add_config_arg(ap)
    ap.add_argument("--out", default=None, help="输出路径（默认 config.paths.template_docx）")
    ap.add_argument("--from-master", default=None,
                    help="改为复制该 docx 并清空正文，样式/编号/页脚沿用原文件")
    args = ap.parse_args()

    cfg = load_config(args.config)
    out = args.out or resolve(cfg, "template_docx")
    path = build(cfg, out, args.from_master)
    print("template saved:", path)


if __name__ == "__main__":
    main()
