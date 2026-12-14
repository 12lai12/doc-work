# -*- coding: utf-8 -*-
"""docx 通用工具库（被 doc-work 其它脚本 import，不单独运行）。

约定：
- 所有插入 pPr/rPr/tcPr/tblPr 子元素都走 insert_ordered()，保证 OOXML 子元素定序正确，
  否则 Word 会静默忽略违序元素（最典型的：spacing 写在 ind 后面 → 行距不生效）。
- 改格式一律操作 run/paragraph 的 XML 属性，别赋值 paragraph.text（会毁掉 run 格式）。
"""
import sys, re
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Twips, Pt

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

# ---- OOXML 子元素定序表（CT_* 规定顺序；只列常用的，未列出的排最后）----
ORDER = {
    "pPr": ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
            "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
            "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
            "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
            "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
            "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"],
    "rPr": ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
            "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden",
            "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
            "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
            "specVanish", "oMath", "rPrChange"],
    "tblPr": ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
              "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd",
              "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription", "tblPrChange"],
    "tcPr": ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap",
             "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers", "cellIns",
             "cellDel", "cellMerge", "tcPrChange"],
    "sectPr": ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz",
               "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt",
               "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid",
               "printerSettings", "sectPrChange"],
    "tblBorders": ["top", "left", "start", "bottom", "right", "end", "insideH", "insideV", "tl2br", "tr2bl"],
    "tcBorders": ["top", "left", "start", "bottom", "right", "end", "insideH", "insideV", "tl2br", "tr2bl"],
}


def el(tag, **attrs):
    """造一个 w: 元素，attrs 不需要带 w: 前缀。"""
    e = OxmlElement("w:" + tag)
    for k, v in attrs.items():
        e.set(qn("w:" + k), str(v))
    return e


def insert_ordered(parent, child):
    """把 child 按 ORDER 插进 parent 的正确位置；同名旧元素先删。"""
    order = ORDER.get(parent.tag.split("}")[1])
    name = child.tag.split("}")[1]
    if order is None:
        parent.append(child)
        return child
    for old in parent.findall(child.tag):
        parent.remove(old)
    rank = order.index(name) if name in order else len(order)
    for sib in list(parent):
        sname = sib.tag.split("}")[1]
        srank = order.index(sname) if sname in order else len(order)
        if srank > rank:
            sib.addprevious(child)
            return child
    parent.append(child)
    return child


# ---------------- 段落 / 字符 ----------------
def find_paras(doc, pred):
    """pred(text) -> bool。返回段落列表（含表格内段落需自行用 iter_all_paras）。"""
    return [p for p in doc.paragraphs if pred(p.text)]


def find_para(doc, pred):
    for p in doc.paragraphs:
        if pred(p.text):
            return p
    return None


def find_para_by_prefix(doc, prefix):
    return find_para(doc, lambda t: t.strip().startswith(prefix))


def set_font(run, ea=None, asc=None, size=None, bold=None, underline=None, color=None):
    """设置 run 的字体（中文走 eastAsia，西文走 ascii/hAnsi），字号单位 pt。"""
    rPr = run._element.get_or_add_rPr()
    if ea or asc:
        rf = rPr.find(qn("w:rFonts"))
        if rf is None:
            rf = insert_ordered(rPr, el("rFonts"))
        if ea:
            rf.set(qn("w:eastAsia"), ea)
        if asc:
            rf.set(qn("w:ascii"), asc)
            rf.set(qn("w:hAnsi"), asc)
    if size is not None:
        for tag in ("sz", "szCs"):
            insert_ordered(rPr, el(tag, val=int(round(size * 2))))
    if bold is not None:
        insert_ordered(rPr, el("b", val="true" if bold else "0"))
    if underline is not None:
        insert_ordered(rPr, el("u", val=("single" if underline else "none")))
    if color:
        insert_ordered(rPr, el("color", val=color))


def set_par(p, first_twips=None, first_chars=None, left_twips=None, hanging_twips=None,
            right_twips=None, line=None, rule=None, jc=None, before_pt=None, after_pt=None,
            page_break_before=None, outline_lvl=None):
    """设置段落格式。长度单位 twips（1 磅 = 20 twips），字号/间距用 pt。"""
    pPr = p._element.get_or_add_pPr()
    if page_break_before is not None:
        if page_break_before:
            insert_ordered(pPr, el("pageBreakBefore"))
        else:
            for old in pPr.findall(qn("w:pageBreakBefore")):
                pPr.remove(old)
    if any(v is not None for v in (first_twips, first_chars, left_twips, hanging_twips, right_twips)):
        ind = el("ind")
        if first_chars is not None:
            ind.set(qn("w:firstLineChars"), str(int(first_chars * 100)))
            ind.set(qn("w:firstLine"), str(int(first_chars * 240)))
        elif first_twips is not None:
            ind.set(qn("w:firstLine"), str(int(first_twips)))
        if left_twips is not None:
            ind.set(qn("w:left"), str(int(left_twips)))
        if hanging_twips is not None:
            ind.set(qn("w:hanging"), str(int(hanging_twips)))
        if right_twips is not None:
            ind.set(qn("w:right"), str(int(right_twips)))
        insert_ordered(pPr, ind)
    if line is not None or before_pt is not None or after_pt is not None:
        sp = el("spacing")
        if before_pt is not None:
            sp.set(qn("w:before"), str(int(before_pt * 20)))
        if after_pt is not None:
            sp.set(qn("w:after"), str(int(after_pt * 20)))
        if line is not None:
            sp.set(qn("w:line"), str(int(line)))
            sp.set(qn("w:lineRule"), rule or "auto")
        insert_ordered(pPr, sp)
    if jc is not None:
        insert_ordered(pPr, el("jc", val=jc))
    if outline_lvl is not None:
        insert_ordered(pPr, el("outlineLvl", val=int(outline_lvl)))


def set_tabs(p, stops):
    """stops: [(pos_twips, 'right'|'left'|'center', 'dot'|'none'|'underscore'), ...]"""
    pPr = p._element.get_or_add_pPr()
    tabs = OxmlElement("w:tabs")
    for pos, val, leader in stops:
        t = el("tab", val=val, pos=int(pos))
        if leader and leader != "none":
            t.set(qn("w:leader"), leader)
        tabs.append(t)
    insert_ordered(pPr, tabs)


# ---------------- 表格 ----------------
def set_table_borders(tbl, sides=None):
    """sides: {'top':'nil','bottom':('single',6), ...}；值为 None 表示 nil。"""
    tblPr = tbl._tbl.tblPr
    tb = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        spec = (sides or {}).get(side)
        e = el(side, val="nil")
        if spec:
            val, sz = spec if isinstance(spec, (tuple, list)) else (spec, 6)
            e.set(qn("w:val"), val)
            e.set(qn("w:sz"), str(sz))
        tb.append(e)
    insert_ordered(tblPr, tb)


def set_cell_borders(cell, bottom=None, others_nil=True):
    """给单元格加下框线（bottom=('single',6)），其余边设为 nil。"""
    tcPr = cell._tc.get_or_add_tcPr()
    tb = OxmlElement("w:tcBorders")
    for side in ("top", "left", "right", "insideH", "insideV"):
        tb.append(el(side, val="nil"))
    if bottom:
        val, sz = bottom if isinstance(bottom, (tuple, list)) else (bottom, 6)
        tb.append(el("bottom", val=val, sz=sz))
    else:
        tb.append(el("bottom", val="nil"))
    insert_ordered(tcPr, tb)


def set_table_layout(tbl, widths_twips, cell_margin_cm=0.05):
    """固定列宽布局：写 tblW/gridCol/tcW + fixed layout + 单元格边距。
    列宽失衡是常见缺陷（默认等分会把长文本列挤成多行），务必显式给宽度。"""
    tblEl = tbl._tbl
    tblPr = tblEl.tblPr
    insert_ordered(tblPr, el("tblW", w=sum(widths_twips), type="dxa"))
    insert_ordered(tblPr, el("tblLayout", type="fixed"))
    mar = OxmlElement("w:tblCellMar")
    for side, v in (("top", 0), ("left", int(cell_margin_cm * 567)),
                    ("bottom", 0), ("right", int(cell_margin_cm * 567))):
        mar.append(el(side, w=v, type="dxa"))
    insert_ordered(tblPr, mar)
    grid = tblEl.find(qn("w:tblGrid"))
    if grid is not None:
        for i, gc in enumerate(grid.findall(qn("w:gridCol"))):
            if i < len(widths_twips):
                gc.set(qn("w:w"), str(int(widths_twips[i])))
    for row in tbl.rows:
        for i, cell in enumerate(row.cells):
            if i < len(widths_twips):
                cell.width = Twips(int(widths_twips[i]))


def table_width_mm(tbl):
    return sum((c.width.twips if c.width else 0) for c in tbl.rows[0].cells) * 25.4 / 1440


# ---------------- 读格式 ----------------
def rinfo(run):
    """读 run 的 中文字体/西文字体/字号pt/粗体/下划线。"""
    d = {"ea": None, "asc": None, "sz": None, "b": False, "u": None}
    rPr = run._element.rPr
    if rPr is None:
        return d
    rf = rPr.find(qn("w:rFonts"))
    if rf is not None:
        d["ea"] = rf.get(qn("w:eastAsia"))
        d["asc"] = rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))
    s = rPr.find(qn("w:sz"))
    if s is not None:
        d["sz"] = int(s.get(qn("w:val"))) / 2
    b = rPr.find(qn("w:b"))
    if b is not None:
        d["b"] = b.get(qn("w:val")) not in ("0", "false")
    u = rPr.find(qn("w:u"))
    if u is not None:
        d["u"] = u.get(qn("w:val"))
    return d


def pinfo(p):
    """读段落 缩进/行距/对齐/分页/大纲级别。"""
    d = {}
    pPr = p._element.pPr
    if pPr is None:
        return d
    ind = pPr.find(qn("w:ind"))
    if ind is not None:
        for k, v in ind.attrib.items():
            d["ind_" + k.split("}")[1]] = v
    sp = pPr.find(qn("w:spacing"))
    if sp is not None:
        for k, v in sp.attrib.items():
            d["sp_" + k.split("}")[1]] = v
    jc = pPr.find(qn("w:jc"))
    if jc is not None:
        d["jc"] = jc.get(qn("w:val"))
    if pPr.find(qn("w:pageBreakBefore")) is not None:
        d["page_break_before"] = True
    ol = pPr.find(qn("w:outlineLvl"))
    if ol is not None:
        d["outline_lvl"] = ol.get(qn("w:val"))
    return d


def iter_all_paras(doc):
    """含表格、页眉页脚的段落遍历（正文顺序）。"""
    def walk(el, parent):
        for ch in el:
            tag = ch.tag.split("}")[1]
            if tag == "p":
                from docx.text.paragraph import Paragraph
                yield Paragraph(ch, parent)
            elif tag in ("tbl", "tr", "tc", "sdt", "sdtContent"):
                yield from walk(ch, parent)
    yield from walk(doc.element.body, doc)
    for sec in doc.sections:
        for part in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            try:
                yield from walk(part._element, part)
            except Exception:
                pass
