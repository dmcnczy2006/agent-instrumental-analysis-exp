# -*- coding: utf-8 -*-
"""docx 工具库：新建报告（Builder）与就地改稿（Docx）两套原语。

设计要点
- 所有长度用 twips（1 cm ≈ 567 twips），直接写 OXML，避免 python-docx 的 EMU 换算歧义。
- 子元素一律按 OOXML schema 顺序插入（set_child），Word 和 LibreOffice 都认。
- 文本标记：*斜体*、^{上标}、_{下标}；中文 run 自动加 eastAsia hint。
- 就地改稿只克隆现有段落/表格的骨架（pPr、rPr、tr、tc），不重新生成整篇。
"""
from __future__ import annotations

import copy

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm

from _common import el_text, iter_blocks, make_backup, resolve, style_cfg, table_rows

# ---------------------------------------------------------------- schema 顺序
PPR_ORDER = [
    "w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr",
    "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd",
    "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap",
    "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN",
    "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind",
    "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc",
    "w:textDirection", "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl",
    "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange",
]
RPR_ORDER = [
    "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps",
    "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss",
    "w:imprint", "w:noProof", "w:snapToGrid", "w:vanish", "w:webHidden",
    "w:color", "w:spacing", "w:w", "w:kern", "w:position", "w:sz", "w:szCs",
    "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd", "w:fitText",
    "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang", "w:eastAsianLayout",
    "w:specVanish", "w:oMath",
]
TBLPR_ORDER = [
    "w:tblStyle", "w:tblpPr", "w:tblOverlap", "w:bidiVisual",
    "w:tblStyleRowBandSize", "w:tblStyleColBandSize", "w:tblW", "w:jc",
    "w:tblCellSpacing", "w:tblInd", "w:tblBorders", "w:shd", "w:tblLayout",
    "w:tblCellMar", "w:tblLook", "w:tblCaption", "w:tblDescription",
]
TCPR_ORDER = [
    "w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge", "w:tcBorders",
    "w:shd", "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign",
    "w:hideMark",
]
TRPR_ORDER = [
    "w:cnfStyle", "w:divId", "w:gridBefore", "w:gridAfter", "w:wBefore",
    "w:wAfter", "w:cantSplit", "w:trHeight", "w:tblHeader", "w:tblCellSpacing",
    "w:jc", "w:hidden",
]
_ORDERS = {
    "w:pPr": PPR_ORDER, "w:rPr": RPR_ORDER, "w:tblPr": TBLPR_ORDER,
    "w:tcPr": TCPR_ORDER, "w:trPr": TRPR_ORDER,
}


def _local(tag):
    return "w:" + tag.split("}")[1]


def _insert_ordered(parent, child):
    order = _ORDERS.get(_local(parent.tag))
    if order is None or _local(child.tag) not in order:
        parent.append(child)
        return
    idx = order.index(_local(child.tag))
    for existing in parent:
        name = _local(existing.tag)
        if name in order and order.index(name) > idx:
            existing.addprevious(child)
            return
    parent.append(child)


def set_child(parent, tag, attrs=None):
    """在 parent 下新建（或替换）tag 子元素，按 schema 顺序插入。"""
    old = parent.find(qn(tag))
    if old is not None:
        parent.remove(old)
    el = OxmlElement(tag)
    for k, v in (attrs or {}).items():
        el.set(qn(k), str(v))
    _insert_ordered(parent, el)
    return el


def cm_to_twips(cm):
    return int(round(cm * 566.93))


# ---------------------------------------------------------------- 文本标记
def parse(markup):
    """把 *斜体*、^{上标}、_{下标} 解析成 (kind, text)；kind ∈ t/i/sup/sub。"""
    out = []
    i = 0
    while i < len(markup):
        if markup.startswith("^{", i):
            j = markup.index("}", i)
            out.append(("sup", markup[i + 2:j]))
            i = j + 1
        elif markup.startswith("_{", i):
            j = markup.index("}", i)
            out.append(("sub", markup[i + 2:j]))
            i = j + 1
        elif markup[i] == "*":
            j = markup.index("*", i + 1)
            out.append(("i", markup[i + 1:j]))
            i = j + 1
        else:
            stops = [k for k in (markup.find("^{", i), markup.find("_{", i),
                                 markup.find("*", i)) if k != -1]
            j = min(stops) if stops else len(markup)
            out.append(("t", markup[i:j]))
            i = j
    return out


def _has_cjk(text):
    return any("\u4e00" <= ch <= "\u9fff" or ch in "，。；：、（）【】“”" for ch in text)


def append_runs(p_el, markup, rpr=None, bold=False, size_pt=None, highlight=False):
    """把标记文本追加成 w:r；rpr 为要继承的 rPr 元素（就地改稿时用）。"""
    for kind, text in parse(markup):
        r = OxmlElement("w:r")
        rPr = copy.deepcopy(rpr) if rpr is not None else OxmlElement("w:rPr")
        r.append(rPr)
        if bold:
            set_child(rPr, "w:b")
        if kind == "i":
            set_child(rPr, "w:i")
            set_child(rPr, "w:iCs")
        elif kind == "sup":
            set_child(rPr, "w:vertAlign", {"w:val": "superscript"})
        elif kind == "sub":
            set_child(rPr, "w:vertAlign", {"w:val": "subscript"})
        if size_pt:
            half = str(int(round(size_pt * 2)))
            set_child(rPr, "w:sz", {"w:val": half})
            set_child(rPr, "w:szCs", {"w:val": half})
        if highlight:
            set_child(rPr, "w:highlight", {"w:val": "yellow"})
        if _has_cjk(text):
            fonts = rPr.find(qn("w:rFonts"))
            if fonts is None:
                fonts = set_child(rPr, "w:rFonts")
            fonts.set(qn("w:hint"), "eastAsia")
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
        p_el.append(r)
    return p_el


def rpr_of(node):
    """取段落/单元格第一个 run 的 rPr；没有就退到 pPr/rPr。"""
    runs = node.findall(qn("w:r"))
    if runs:
        rpr = runs[0].find(qn("w:rPr"))
        if rpr is not None:
            return rpr
    pPr = node.find(qn("w:pPr"))
    return pPr.find(qn("w:rPr")) if pPr is not None else None


def clean_para(node):
    """复制段落骨架，只留 pPr（就地插入新段时用）。"""
    p = copy.deepcopy(node)
    for ch in list(p):
        if ch.tag != qn("w:pPr"):
            p.remove(ch)
    return p


def clear_runs(p_el):
    for ch in list(p_el):
        if ch.tag in (qn("w:r"), qn("w:proofErr"), qn("w:hyperlink"),
                      qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
            p_el.remove(ch)


# ---------------------------------------------------------------- 编号
def add_num(document, abstract_id, start=1):
    """新建一个 w:num 指向 abstractNum，并用 startOverride 让编号从 start 开始。"""
    numbering = document.part.numbering_part.element
    ids = [int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))]
    new_id = max(ids) + 1 if ids else 1
    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(new_id))
    abs_el = OxmlElement("w:abstractNumId")
    abs_el.set(qn("w:val"), str(abstract_id))
    num.append(abs_el)
    for lvl in (0, 1):
        ov = OxmlElement("w:lvlOverride")
        ov.set(qn("w:ilvl"), str(lvl))
        so = OxmlElement("w:startOverride")
        so.set(qn("w:val"), str(start))
        ov.append(so)
        num.append(ov)
    numbering.append(num)
    return new_id


def _set_numpr(pPr, num_id, ilvl):
    numPr = set_child(pPr, "w:numPr")
    lvl = OxmlElement("w:ilvl")
    lvl.set(qn("w:val"), str(ilvl))
    numPr.append(lvl)
    nid = OxmlElement("w:numId")
    nid.set(qn("w:val"), str(num_id))
    numPr.append(nid)


# ---------------------------------------------------------------- 构建
class Builder:
    """在文档末尾（sectPr 之前）追加内容。"""

    def __init__(self, document, cfg=None):
        self.d = document
        self.s = style_cfg(cfg or {})
        self.line = str(int(round(240 * float(self.s.get("line_spacing", 1.15)))))
        self.indent = str(self.s.get("first_line_indent_twips", 420))

    # -- 底层 --
    def _p(self, markup="", *, style_id=None, jc=None, before=None, after=0,
           line=None, first_line=None, left=None, hanging=None,
           keep_next=False, keep_lines=False, num=None, bold=False,
           size_pt=None, highlight=False):
        p = self.d.add_paragraph()
        pPr = p._p.get_or_add_pPr()
        if style_id:
            set_child(pPr, "w:pStyle", {"w:val": style_id})
        if keep_next:
            set_child(pPr, "w:keepNext")
        if keep_lines:
            set_child(pPr, "w:keepLines")
        set_child(pPr, "w:widowControl")
        if num is not None:
            _set_numpr(pPr, num[0], num[1])
        sp = {"w:line": line or self.line, "w:lineRule": "auto"}
        if before is not None:
            sp["w:before"] = str(before)
        if after is not None:
            sp["w:after"] = str(after)
        set_child(pPr, "w:spacing", sp)
        ind = {}
        if first_line is not None:
            ind["w:firstLine"] = str(first_line)
        if left is not None:
            ind["w:left"] = str(left)
        if hanging is not None:
            ind["w:hanging"] = str(hanging)
        if ind:
            set_child(pPr, "w:ind", ind)
        if jc:
            set_child(pPr, "w:jc", {"w:val": jc})
        append_runs(p._p, markup, bold=bold, size_pt=size_pt, highlight=highlight)
        return p

    # -- 标题页 --
    def title(self, text):
        return self._p(text, style_id=self.s.get("title_style_id", "a3"),
                       after=40, line="240", keep_next=True)

    def centered(self, text, after=0):
        return self._p(text, jc="center", after=after)

    # -- 章节 --
    def num(self, start=1):
        """新建一个从 start 开始的编号实例。

        每个一级编号块（目的/原理/内容/思考题）和每个小节的二级编号都应各取一个，
        否则 1. / 1) 会跨块连续编号。
        """
        return add_num(self.d, self.s.get("numbering_abstract_id", 5), start=start)

    def section(self, text):
        """【…】一级节标题。"""
        return self._p(text, jc="left", before=160, after=60, keep_next=True, bold=True)

    def item(self, text, num_id, keep=True, after=20):
        """一级编号条目（1. 2. …）。"""
        return self._p(text, style_id=self.s.get("list_style_id", "a9"),
                       num=(num_id, 0), left=420, hanging=420,
                       keep_next=keep, after=after)

    def sub(self, text, num_id, keep=False, after=0):
        """二级编号条目（1) 2) …）。"""
        return self._p(text, style_id=self.s.get("list_style_id", "a9"),
                       num=(num_id, 1), left=800, hanging=440,
                       keep_next=keep, after=after)

    def para(self, text, after=0):
        return self._p(text, first_line=self.indent, after=after)

    def answer(self, text, after=40):
        return self._p(text, first_line=self.indent, after=after)

    def formula(self, text, after=80):
        return self._p(text, jc="center", before=60, after=after)

    def small_note(self, text, after=40):
        """表注/图注下的小字说明。"""
        return self._p(text, first_line=0, after=after,
                       size_pt=self.s.get("table_note_pt", 12))

    def caption_above(self, text, after=40):
        """表题：在表上方，加粗居中，与表同页。"""
        return self._p(text, jc="center", before=60, after=after, keep_next=True,
                       bold=True, size_pt=self.s.get("table_caption_pt", 12))

    def caption_below(self, text, after=60):
        """图题：在图下方，加粗居中。"""
        return self._p(text, jc="center", after=after, keep_next=True,
                       bold=True, size_pt=self.s.get("figure_caption_pt", 10.5))

    def page_break(self):
        p = self.d.add_paragraph()
        r = OxmlElement("w:r")
        br = OxmlElement("w:br")
        br.set(qn("w:type"), "page")
        r.append(br)
        p._p.append(r)
        return p

    # -- 三线表 --
    def table(self, header, rows, widths, caption=None, note=None):
        """widths 单位 twips，列数必须与 header 一致。"""
        if caption:
            self.caption_above(caption)
        tbl = self.d.add_table(rows=len(rows) + 1, cols=len(widths))
        tbl.autofit = False
        tblPr = tbl._tbl.tblPr
        set_child(tblPr, "w:tblStyle", {"w:val": self.s.get("table_style_id", "a1")})
        set_child(tblPr, "w:tblW", {"w:w": str(sum(widths)), "w:type": "dxa"})
        set_child(tblPr, "w:jc", {"w:val": "center"})
        set_child(tblPr, "w:tblLayout", {"w:type": "fixed"})
        look = set_child(tblPr, "w:tblLook", {"w:val": "0000"})
        for attr in ("firstColumn", "firstRow", "lastColumn", "lastRow",
                     "noHBand", "noVBand"):
            look.set(qn("w:" + attr), "0")
        sz = self.s.get("table_border_top_bottom", 8)
        borders = set_child(tblPr, "w:tblBorders")
        for edge, size in (("top", sz), ("left", 0), ("bottom", sz),
                           ("right", 0), ("insideH", 0), ("insideV", 0)):
            el = OxmlElement("w:" + edge)
            el.set(qn("w:val"), "single" if size else "nil")
            el.set(qn("w:sz"), str(size))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "000000")
            borders.append(el)
        self._set_grid(tbl._tbl, widths)

        data = [header] + rows
        for r_i, row in enumerate(data):
            tr = tbl.rows[r_i]._tr
            trPr = tr.get_or_add_trPr()
            set_child(trPr, "w:cantSplit")
            if r_i == 0:
                set_child(trPr, "w:tblHeader")
            for c_i, val in enumerate(row):
                tc = tr.findall(qn("w:tc"))[c_i]
                tcPr = tc.get_or_add_tcPr()
                set_child(tcPr, "w:tcW", {"w:w": str(widths[c_i]), "w:type": "dxa"})
                if r_i == 0:
                    tcB = set_child(tcPr, "w:tcBorders")
                    bottom = OxmlElement("w:bottom")
                    bottom.set(qn("w:val"), "single")
                    bottom.set(qn("w:sz"), str(self.s.get("table_border_header", 4)))
                    bottom.set(qn("w:space"), "0")
                    bottom.set(qn("w:color"), "000000")
                    tcB.append(bottom)
                p_el = tc.findall(qn("w:p"))[0]
                for extra in tc.findall(qn("w:p"))[1:]:
                    tc.remove(extra)
                clear_runs(p_el)
                pPr = p_el.get_or_add_pPr()
                set_child(pPr, "w:spacing", {"w:before": "0", "w:after": "0",
                                            "w:line": "240", "w:lineRule": "auto"})
                set_child(pPr, "w:jc", {"w:val": "center"})
                append_runs(p_el, str(val), bold=(r_i == 0),
                            size_pt=self.s.get("table_text_pt", 12))
        if note:
            self.small_note(note)
        return tbl

    @staticmethod
    def _set_grid(tbl_el, widths):
        grid = tbl_el.find(qn("w:tblGrid"))
        if grid is None:
            grid = OxmlElement("w:tblGrid")
            tbl_el.insert(1, grid)
        for gc in list(grid):
            grid.remove(gc)
        for w in widths:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(w))
            grid.append(gc)

    # -- 图 --
    def picture(self, path, width_cm=13.0, caption=None):
        p = self.d.add_paragraph()
        pPr = p._p.get_or_add_pPr()
        set_child(pPr, "w:keepNext")
        set_child(pPr, "w:spacing", {"w:before": "60", "w:after": "20",
                                     "w:line": self.line, "w:lineRule": "auto"})
        set_child(pPr, "w:jc", {"w:val": "center"})
        p.add_run().add_picture(path, width=Cm(width_cm))
        if caption:
            self.caption_below(caption)
        return p


def clear_body(doc):
    """清空正文，只留 sectPr（样式、编号、页脚、页面设置全部保留）。"""
    body = doc.element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def new_document(cfg, template=None, title=None, author=None, date=None):
    """复制母版、清空正文，返回 (doc, Builder)。"""
    tpl = template or resolve(cfg, "template_docx", must_exist=True)
    doc = Document(tpl)
    clear_body(doc)
    b = Builder(doc, cfg)
    if title:
        b.title(title)
    if author:
        b.centered(author)
    if date:
        b.centered(date, after=80)
    return doc, b


# ---------------------------------------------------------------- 就地改稿
class Docx:
    """在已有 docx 上就地改：克隆骨架插入、替换文字、改列宽。

    改前用 backup_tag 备份；改完 save()。不要用它重新生成整篇。
    """

    def __init__(self, path, backup_tag=None):
        self.path = path
        self.backup = make_backup(path, backup_tag) if backup_tag else None
        self.doc = Document(path)
        self.body = self.doc.element.body

    # -- 定位 --
    def blocks(self):
        return list(iter_blocks(self.body))

    def paragraphs(self):
        return [el for kind, el in self.blocks() if kind == "p"]

    def tables(self):
        return [el for kind, el in self.blocks() if kind == "tbl"]

    def find(self, text, start=0, nth=0, exact=False):
        """按文本定位段落，返回 w:p 元素；找不到抛 KeyError。"""
        hits = []
        for i, p in enumerate(self.paragraphs()):
            if i < start:
                continue
            t = el_text(p)
            if (t == text) if exact else t.startswith(text):
                hits.append(p)
        if len(hits) <= nth:
            raise KeyError("未找到段落：%r（start=%d, nth=%d）" % (text, start, nth))
        return hits[nth]

    def find_index(self, text, start=0, nth=0, exact=False):
        paras = self.paragraphs()
        hits = [i for i, p in enumerate(paras)
                if i >= start and ((el_text(p) == text) if exact else el_text(p).startswith(text))]
        if len(hits) <= nth:
            raise KeyError("未找到段落：%r" % text)
        return hits[nth]

    # -- 段落操作 --
    def insert_para_after(self, anchor, markup, template=None, keep_next=False,
                          bold=False, highlight=False, size_pt=None):
        """在 anchor 之后插入一段；template 给出继承样式的段落。"""
        tpl = template if template is not None else anchor
        p = clean_para(tpl)
        pPr = p.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p.insert(0, pPr)
        if keep_next and pPr.find(qn("w:keepNext")) is None:
            set_child(pPr, "w:keepNext")
        append_runs(p, markup, rpr=rpr_of(tpl), bold=bold,
                    size_pt=size_pt, highlight=highlight)
        anchor.addnext(p)
        return p

    def replace_text(self, p_el, markup, bold=None, highlight=False, size_pt=None):
        """整段换文字，保留第一个 run 的 rPr（就地改稿用）。"""
        rpr = rpr_of(p_el)
        clear_runs(p_el)
        append_runs(p_el, markup, rpr=rpr, bold=bool(bold),
                    highlight=highlight, size_pt=size_pt)
        return p_el

    def delete(self, el):
        el.getparent().remove(el)

    def insert_after(self, anchor, node):
        anchor.addnext(node)
        return node

    # -- 表格操作 --
    def clone_table(self, tbl_el):
        return copy.deepcopy(tbl_el)

    def set_col_widths(self, tbl_el, widths):
        tblPr = tbl_el.find(qn("w:tblPr"))
        set_child(tblPr, "w:tblW", {"w:w": str(sum(widths)), "w:type": "dxa"})
        grid = tbl_el.find(qn("w:tblGrid"))
        for gc in list(grid):
            grid.remove(gc)
        for w in widths:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(w))
            grid.append(gc)
        for tr in tbl_el.findall(qn("w:tr")):
            for tc, w in zip(tr.findall(qn("w:tc")), widths):
                tcPr = tc.get_or_add_tcPr()
                set_child(tcPr, "w:tcW", {"w:w": str(w), "w:type": "dxa"})

    def set_table(self, tbl_el, header, rows, widths=None):
        """用模板表的表头行/数据行骨架重建内容（行数、列数都可变）。"""
        trs = tbl_el.findall(qn("w:tr"))
        hdr_tpl, data_tpl = trs[0], trs[1] if len(trs) > 1 else trs[0]
        for tr in trs:
            tbl_el.remove(tr)
        ncols = len(header)

        def build(tpl, cells, is_data):
            tr = copy.deepcopy(tpl)
            tcs = tr.findall(qn("w:tc"))
            while len(tcs) < ncols:                      # 列不够：克隆最后一格
                tc = copy.deepcopy(tcs[-1])
                tcs[-1].addnext(tc)
                tcs = tr.findall(qn("w:tc"))
            while len(tcs) > ncols:                      # 列多了：删掉多余的
                tr.remove(tcs[-1])
                tcs = tr.findall(qn("w:tc"))
            for i, val in enumerate(cells):
                tc = tcs[i]
                tcPr = tc.find(qn("w:tcPr"))
                if tcPr is not None:
                    for gs in tcPr.findall(qn("w:gridSpan")):
                        tcPr.remove(gs)
                ps = tc.findall(qn("w:p"))
                p_el = ps[0]
                for extra in ps[1:]:
                    tc.remove(extra)
                clear_runs(p_el)
                append_runs(p_el, str(val), rpr=rpr_of(tcs[i]))
                if is_data:
                    pPr = p_el.find(qn("w:pPr"))
                    if pPr is not None:
                        for kn in pPr.findall(qn("w:keepNext")):
                            pPr.remove(kn)
            return tr

        tbl_el.append(build(hdr_tpl, list(header), False))
        for row in rows:
            tbl_el.append(build(data_tpl, list(row), True))
        if widths:
            self.set_col_widths(tbl_el, widths)
        return tbl_el

    # -- 落盘 --
    def save(self, path=None):
        self.doc.save(path or self.path)
        return path or self.path


def read_table(tbl_el):
    return table_rows(tbl_el)
