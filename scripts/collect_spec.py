import sys, os, re, json, zipfile
import lxml.etree as ET
from docx import Document
from docx.oxml.ns import qn

NL = chr(10)


def w2i(v):
    """XML 数值属性宽松转 int——外部生成器（pdf2docx 等）会写 "0.0" 浮点字面量，裸 int() 当场炸
    （实测：quick 转出的产物在 check 里崩成 ValueError，误像文档坏了）。"""
    try:
        return int(float(v))
    except (TypeError, ValueError):
        return None
HAN = re.compile("[" + chr(0x4e00) + "-" + chr(0x9fff) + "]")
FO, FC = chr(0xff08), chr(0xff09)          # 全角括号
NUM = "(?:[A-Z]\\s?[0-9]{0,4}|[0-9]{1,4})"          # 章号：1 / 12 / A / A1
FIGCAP = re.compile("^" + chr(0x56fe) + "\\s?" + NUM + "\\s?[-.\uff0e]\\s?[0-9]")   # 图n-m / 图A.1
TABCAP = re.compile("^" + chr(0x8868) + "\\s?" + NUM + "\\s?[-.\uff0e]\\s?[0-9]")   # 表n-m / 表A-1
FIGTAG = re.compile(chr(0x56fe) + "\\s?" + NUM + "\\s?[-.\uff0e]\\s?[0-9]{1,2}")
CODEISH = re.compile("[A-Za-z_][A-Za-z_0-9.]*\\s*[(.]|def |import |cv2|self|print|return|=")
# 代码块常用等宽字体（第六轮复测 R1）：is_code 的内容闸对「汉字≥6」一律放行不成代码，# 引用中文的终端输出行会被 outline_missing 误伤。格式判据与汉字数无关——段底纹或等宽字体任一命中即视为代码。
MONO = re.compile("^(Consolas|Courier New|Courier|Lucida Console|Monaco|Menlo|Cascadia Mono|Cascadia Code|"                    "Source Code Pro|JetBrains Mono|DejaVu Sans Mono|Liberation Mono|SF Mono|Fixedsys|Terminal)$", re.I)
# 样式名判标题：Heading 1 / 标题 1（中英文版 Word 的内置标题样式名都落在这两类里）
STYLE_HEAD = re.compile("^(" + "Heading" + "|" + chr(0x6807) + chr(0x9898) + ")\\s*[1-9]", re.I)

# w:pPr 子元素必须按此定序（Word 对乱序会报错或不生效）
ORDER = ["w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr",
         "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd",
         "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct",
         "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd",
         "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents",
         "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
         "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr",
         "w:sectPr", "w:pPrChange"]


def is_code(t):
    if len(HAN.findall(t)) >= 6:      # 汉字 ≥6 的段落不判代码：代码行的中文注释不会这么长
        return False
    if len(t) > 120:                  # 长段（英文摘要等）不判代码：代码行是短的
        return False
    if FILT_hit(t):
        return True
    bal = t.count("(") - t.count(")")
    dq = t.count(chr(0x201c)) - t.count(chr(0x201d))
    return abs(bal) > 1 or abs(dq) > 1


def FILT_hit(t):
    return bool(CODEISH.search(t))


def half_ok(t):
    d = 0
    for ch in t:
        if ch == "(":
            d += 1
        elif ch == ")":
            d -= 1
        if d > 0:
            return True
    return False


def ppr_order(pc):
    pp = pc.find(qn("w:pPr"))
    if pp is None:
        return True
    names = ["w:" + c.tag.split("}")[-1] for c in pp]
    idx = [ORDER.index(n) for n in names if n in ORDER]
    return all(idx[i] <= idx[i + 1] for i in range(len(idx) - 1))


def _ea(r):
    rp = r._element.find(qn("w:rPr"))
    if rp is None:
        return None
    rf = rp.find(qn("w:rFonts"))
    return None if rf is None else rf.get(qn("w:eastAsia"))


def m(p, i):
    out = {"i": i, "text": p.text.strip(), "size": None, "ea": None,
           "bold": None, "jc": None, "lvl": None, "style": None, "sname": None, "line": None, "lineRule": None,
           "flc": None, "tab": None, "ppr_ok": ppr_order(p._p),
           "asc": None, "shaded": False, "codefmt": False}
    try:
        out["sname"] = p.style.name        # 样式显示名：内置 Heading 排版的文档靠它才看得见标题
    except Exception:
        pass
    for r in p.runs:
        if (r.text or "").strip():
            if r.font.size is not None:
                out["size"] = round(r.font.size.pt, 1)
            out["ea"] = _ea(r)
            rp = r._element.find(qn("w:rPr"))
            rf = None if rp is None else rp.find(qn("w:rFonts"))
            if rf is not None:
                out["asc"] = rf.get(qn("w:ascii")) or rf.get(qn("w:hAnsi"))   # 西文字体名：等宽判据用（R1）
            out["bold"] = bool(r.bold)
            break
    # 高层属性会因新版 Word 的字面量（jc="start"）抛 ValueError，一律读原始 XML
    pp = p._p.pPr
    if pp is not None:
        sg = pp.find(qn("w:spacing"))
        if sg is not None:
            out["line"] = sg.get(qn("w:line"))
            out["lineRule"] = sg.get(qn("w:lineRule"))
        ind = pp.find(qn("w:ind"))
        if ind is not None:
            out["flc"] = ind.get(qn("w:firstLineChars"))
        ol = pp.find(qn("w:outlineLvl"))
        if ol is not None:
            out["lvl"] = ol.get(qn("w:val"))
        ps = pp.find(qn("w:pStyle"))
        if ps is not None:
            out["style"] = ps.get(qn("w:val"))   # 样式名（Heading1 等）：标题走样式时 body 里没有 outlineLvl
        shd = pp.find(qn("w:shd"))
        if shd is not None and (shd.get(qn("w:fill")) or "auto").lower() not in ("auto", ""):
            out["shaded"] = True   # 段有实底色——代码块/终端块的典型形态（R1 格式判据之一）
        jc = pp.find(qn("w:jc"))
        if jc is not None:
            out["jc"] = jc.get(qn("w:val"))
        ts = pp.find(qn("w:tabs"))
        if ts is not None:
            for tb in ts.findall(qn("w:tab")):
                if tb.get(qn("w:val")) == "right":
                    out["tab"] = (tb.get(qn("w:pos")), tb.get(qn("w:leader")))
    # 格式判据（R1）：底纹段或西文等宽段＝代码形态，与汉字数无关；outline 判据据此排除，
    # 不再只靠 is_code 的内容闸（第六轮复测：报告自己的中文终端行就是活样本）。
    out["codefmt"] = bool(out["shaded"] or (out["asc"] and MONO.match(out["asc"])))
    return out


def is_heading(t):
    if not t or len(t) > 42 or not HAN.search(t):
        return False
    if t.endswith(chr(0x3002)) or chr(0xff1a) in t[:6]:
        return False
    for d in (chr(0x5e74), chr(0x6708), chr(0x65e5)):     # 封面日期行不是标题
        if d in t[:12]:
            return False
    # 中文数字要带「十/百」，否则「第十章」「第十八章」照样漏（同一支判据的另一半缺口）。
    di = chr(0x4e00) + chr(0x4e8c) + chr(0x4e09) + chr(0x56db) + chr(0x4e94) + chr(0x516d) + chr(0x4e03) + chr(0x516b) + chr(0x4e5d) + chr(0x5341) + chr(0x767e)
    # 三支：第N章 / 第N节 / N.N。旧写法在「章」后多拼了一个右方括号，正则把它当字面量，
    # 于是第N章这一支永不匹配（2026-12-15 外部评测 P1-1：outline_missing 对章式标题恒为空）。
    cn = "[ ]?[" + di + "0-9]{1,3}[ ]?"   # 数字与「章/节」之间夹空格是排版变体（「第 3 章」），旧写法直接漏
    pat = ("^(?:" + chr(0x7b2c) + cn + chr(0x7ae0) + "|" +
           chr(0x7b2c) + cn + chr(0x8282) + "|[0-9]{1,2}\\.[0-9]{1,2})")
    return bool(re.match(pat, t))


def punct_hits(rows, strict=False):
    """默认只报同一对括号一半全角一半半角；strict 再要求全半角与内容语种一致（风格项，别当 bug 追）。"""
    res = []
    for r in rows:
        t = r["text"]
        if not t or is_code(t):          # 代码区一律不判标点全半角
            continue
        st = []
        for j, ch in enumerate(t):
            if ch in ("(", FO):
                st.append((ch, j))
            elif ch in (")", FC):
                if not st:               # 落单的闭括号：不配对，不动它
                    continue
                o, k = st.pop()
                inn = t[k + 1:j]
                if (o == "(") != (ch == ")"):                # 一半全一半才叫混配（开闭本来就不同字）
                    res.append((r["i"], t[max(0, k - 10):j + 10]))
                    continue
                # 只有 ASCII 字母数字贴边才算标识符（汉字 isalnum 也为真，别用它判）
                edge = bool(re.search("[A-Za-z0-9]", t[max(0, k - 1):k] + t[j + 1:j + 2]))
                nested = "(" in inn or ")" in inn        # 半角括号嵌套 = 代码/公式语境，不动
                want_full = bool(HAN.search(inn)) and not is_code(inn) and not nested and not edge
                if strict and want_full != (ch == FC):
                    res.append((r["i"], t[max(0, k - 10):j + 10]))
    return res


def double_punct(rows):
    bad = []
    chars = chr(0x3002) + chr(0xff0c) + chr(0xff1b) + chr(0x3001) + chr(0xff1f) + chr(0xff01)
    for r in rows:
        t = r["text"]
        for c in chars:
            at = t.find(c + c)
            if at >= 0:
                bad.append((r["i"], t[max(0, at - 6):at + 8]))
    return bad


def mode(vals):
    c = {}
    for v in vals:
        if v is None:
            continue
        c[v] = c.get(v, 0) + 1
    if not c:
        return None
    return sorted(c.items(), key=lambda kv: (-kv[1], str(kv[0])))[0][0]



def iter_paras(d):
    """正文 + 表格单元格里的段落。d.paragraphs 静默丢弃表格，封面/报表字段常藏在表格里，
    只看 d.paragraphs 会把"有"读成"没有"（实测：参考件封面的六行字段全在两张表里）。"""
    from docx.text.paragraph import Paragraph

    def walk(el):
        for ch in el.iterchildren():
            tag = ch.tag.split("}")[-1]
            if tag == "p":
                yield Paragraph(ch, d)
            elif tag in ("tbl", "tr", "tc", "sdt", "sdtContent", "txbxContent"):
                for sub in walk(ch):
                    yield sub

    for p in walk(d.element.body):
        yield p


COVER_LABEL = re.compile(r'^\s*([\u4e00-\u9fa5A-Za-z][\u4e00-\u9fa5A-Za-z \u3000]{0,12}?)\s*[\uff1a:]\s*')
COVER_LABEL_NC = re.compile(r'^\s*([\u4e00-\u9fa5][\u4e00-\u9fa5 \u3000]{1,9})$')
COVER_SCAN = 60      # 只看文档前 60 段（封面/首页范围）


def cover_info(d):
    """封面这一个面：检没检测到、找到哪些「标签：」字段、填空线是哪种实现。
    不内置任何模板的必备字段清单——那属于档案（spec.json 的 cover.required）。
    注意：线"对齐不对齐"XML 层判不了，必须渲图（layout_probe.py）。"""
    paras = list(iter_paras(d))[:COVER_SCAN]
    labels = []
    for p in paras:
        t = (p.text or "").strip()
        m = COVER_LABEL.match(t)
        if m:
            lab = re.sub(r'[\s\u3000]+', '', m.group(1))
            if lab:
                labels.append(lab)
            continue
        m2 = COVER_LABEL_NC.match(t)
        if m2 and re.search(r'[\s\u3000]{2,}', t):
            lab2 = re.sub(r'[\s\u3000]+', '', m2.group(1))
            if 2 <= len(lab2) <= 8 and not re.search('[0-9]', lab2):
                labels.append(lab2)
    detected = len(labels) >= 2
    border = False
    for tbl in d.tables:
        for row in tbl.rows:
            for cell in row.cells:
                tcPr = cell._tc.find(qn("w:tcPr"))
                if tcPr is None:
                    continue
                tcb = tcPr.find(qn("w:tcBorders"))
                if tcb is None:
                    continue
                for side in tcb.findall(qn("w:bottom")):
                    if side.get(qn("w:val")) not in (None, "nil", "none"):
                        border = True
    underline = any(p._p.find(".//" + qn("w:u")) is not None for p in paras)
    return {"detected": bool(detected), "fields_found": labels[:15],
            "fields_missing": [],          # 缺什么由档案的 cover.required 说了算
            "line_style": "border" if border else ("underline" if underline else "none")}


CAPLIKE = re.compile("^[" + chr(0x56fe) + chr(0x8868) + "]\\s?[A-Za-z]?\\s?[0-9" +
                     chr(0x4e00) + "-" + chr(0x5341) + "]")


def unrecognized(d, rows):
    """零静默：形态像图注/表注却不被 FIGCAP/TABCAP 识别的段落，以及读不到的容器（文本框）。
    计数非 0 说明"没报错"只是没看见，不是没问题。"""
    caps = []
    for r in rows:
        t = r["text"]
        if not t or len(t) > 80:
            continue
        if CAPLIKE.match(t) and not (FIGCAP.match(t) or TABCAP.match(t)):
            caps.append([r["i"], t[:40]])
    boxes = sum(1 for e in d.element.body.iter() if e.tag.endswith("}txbxContent"))
    # count 只算"形态像图注/表注却认不出"的段落——那是真静默；
    # 文本框单独报：用了文本框不等于错，但正文里的框外内容 paragraphs 读不到，须人工过一眼。
    return {"caption_like": caps[:10], "textboxes": boxes, "count": len(caps)}


def _page_split_ok(d, z):
    """首页不同(titlePg)或奇偶页不同(evenAndOddHeaders)时，页脚本就分成多个部件，
    PAGE 域出现在 2 个以上部件属正常，不该判红。"""
    try:
        for s in d.sections:
            if s._sectPr.find(qn("w:titlePg")) is not None:
                return True
        if "word/settings.xml" in z.namelist():
            st = z.read("word/settings.xml").decode("utf-8", "ignore")
            if "evenAndOddHeaders" in st:
                return True
    except Exception:
        pass
    return False


def layout_facts(d):
    """版式硬事实：版心宽度、表格是否溢出版心、首行缩进是否疑似多乘 100、缩进声明是否自相矛盾。
    这几项都是"XML 看着都对、Word 打开才发现歪"的静默错，必须由机器数出来。"""
    tw = None
    try:
        sp = d.sections[0]._sectPr
        pg = sp.find(qn("w:pgSz"))
        mar = sp.find(qn("w:pgMar"))
        if pg is not None and mar is not None:
            tw = int(pg.get(qn("w:w"))) - int(mar.get(qn("w:left"))) - int(mar.get(qn("w:right")))
    except Exception:
        tw = None
    over = []
    if tw:
        for i, t in enumerate(d.tables, 1):
            tblPr = t._tbl.tblPr
            ind = 0
            ie = tblPr.find(qn("w:tblInd")) if tblPr is not None else None
            if ie is not None and ie.get(qn("w:w")):
                ind = w2i(ie.get(qn("w:w"))) or 0
            gcs = [x for x in (w2i(g.get(qn("w:w"))) for g in t._tbl.iter(qn("w:gridCol")) if g.get(qn("w:w"))) if x is not None]
            if gcs and ind + sum(gcs) > tw + 20:
                over.append({"table": i, "ind": ind, "grid": sum(gcs), "text_width": tw,
                             "over": ind + sum(gcs) - tw})
    try:
        dd = d.styles.element.find(qn("w:docDefaults"))
        sz = dd.find(".//" + qn("w:sz")) if dd is not None else None
        dflt_size = float(sz.get(qn("w:val"))) / 2.0 if sz is not None and sz.get(qn("w:val")) else None
    except Exception:
        dflt_size = None
    flc_over = 0        # >2000：几乎只可能是多乘了 100
    flc_big = 0         # 400~2000：大缩进，可能是封面排版手法，报 NOTE 不判红
    ind_conflict = []
    heading_ind = 0
    for i, para in enumerate(d.paragraphs):
        pPr = para._p.find(qn("w:pPr"))
        if pPr is None:
            continue
        ie = pPr.find(qn("w:ind"))
        if ie is None:
            continue
        vc = ie.get(qn("w:firstLineChars"))
        vt = ie.get(qn("w:firstLine"))
        if vc and vc.isdigit():
            if int(vc) > 2000:
                flc_over += 1
            elif int(vc) > 400:
                flc_big += 1
        # 同段同时写 firstLineChars 与 firstLine：换算后必须一致，否则 Word 以字符值为准、
        # 另一处声明静默失效——肉眼看不出来，只有把两个值换算出来比才知道
        if vc and vc.isdigit() and vt and vt.lstrip('-').isdigit():
            size = None
            for r in para.runs:
                if r.font.size is not None:
                    size = r.font.size.pt
                    break
            if size is None:
                st = para.style
                while st is not None and size is None:
                    if st.font.size is not None:
                        size = st.font.size.pt
                    st = st.base_style
            if size is None:
                size = dflt_size      # 退到文档默认字号（docDefaults），仍取不到才跳过
            if size is None:
                continue
            chars_twips = int(vc) * size * 20 / 100.0
            if abs(int(vt) - chars_twips) > 40:
                ind_conflict.append({"para": i, "firstLine": int(vt),
                                     "firstLineChars": int(vc),
                                     "chars_as_twips": round(chars_twips),
                                     "text": (para.text or "")[:24]})
        if (vc and vc.isdigit() and int(vc) > 0) or (vt and vt.lstrip('-').isdigit() and int(vt) > 0):
            ol = pPr.find(qn("w:outlineLvl"))
            if ol is not None:
                heading_ind += 1
    boxes = sum(1 for e in d.element.body.iter() if e.tag.endswith("}txbxContent"))
    return {"text_width": tw, "tbl_over": over, "firstline_over": flc_over,
            "firstline_big": flc_big,
            "ind_conflict": ind_conflict, "heading_with_indent": heading_ind,
            "scanned": {"paragraphs": len(d.paragraphs), "tables": len(d.tables),
                        "textboxes": boxes,
                        "images": len([e for e in d.element.body.iter() if e.tag.endswith("}blip")])}}


def spec_of(path, strict=False):
    d = Document(path)
    rows = [m(p, i) for i, p in enumerate(d.paragraphs)]
    l1 = [r for r in rows if r["lvl"] == "0" and r["text"]]
    l2 = [r for r in rows if r["lvl"] == "1" and r["text"]]
    # 只靠内置标题样式、body 里没有 w:outlineLvl 的段落——本技能判标题认 outlineLvl，这类稿子的
    # l1/l2 计数会整段落空（2026-12-15 外部评测 P1-1 的掩护效应），单列出来供 check 出声。
    sh = [r for r in rows if r["sname"] and STYLE_HEAD.match(r["sname"]) and r["lvl"] is None and r["text"]]
    caps = [r for r in rows if FIGCAP.match(r["text"]) or TABCAP.match(r["text"])]
    toc = [r for r in rows if r["tab"] and r["text"] and re.search("[0-9]$", r["text"])]
    used = set([r["i"] for r in l1 + l2 + caps + toc])
    body_all = [r for r in rows if r["text"] and r["i"] not in used]
    # 代码段＝内容闸 or 格式判据（R1，第六轮复测）：底纹段/等宽段不再因汉字多漏进标题判据；
    # used 并入段号后，outline_missing 与采样都自动摘掉它们。
    code = [r for r in body_all if is_code(r["text"]) or r["codefmt"]]
    body = [r for r in body_all if not (is_code(r["text"]) or r["codefmt"])]
    # 代码段不是「漏了大纲级别的标题」：以章形态起头的代码行以前会被 outline_missing 计入
    # （外部评测第五轮 N4，分水岭只是有没有显式字号）——判据偏严，但含代码示例的技术稿会无端吃红。
    used |= set([r["i"] for r in code])
    z = zipfile.ZipFile(path)
    pf = []
    # 外部评测 P3「页脚 PAGE 域检测不到」：扫描面本就覆盖 word/ 全部 xml 部件（含 header/footer），
    # 真正漏的是形态——旧正则只认 <w:instrText> 域代码，简写域 <w:fldSimple w:instr="PAGE …"> 整个不认。
    FIELD = re.compile("<w:instrText[^>]*>[^<]*\\bPAGE\\b|<w:fldSimple[^>]*\\bPAGE\\b")
    for nm in z.namelist():
        if nm.startswith("word/") and nm.endswith(".xml"):
            if FIELD.search(z.read(nm).decode("utf-8", "ignore")):
                pf.append(nm)
    tags = sorted(set(FIGTAG.findall("  ".join([r["text"] for r in rows if FIGCAP.match(r["text"])]))))

    def _appx_tag(tag):          # 图A.1 = 附录图（编号带字母），不要求逐张被正文引用
        return bool(re.search("[A-Z]", tag[len(chr(0x56fe)):]))

    body_tags = [t for t in tags if not _appx_tag(t)]
    appx_tags = [t for t in tags if _appx_tag(t)]
    # 引用可能落在被误判成代码的句子里，所以扫全部非图注段
    cites = sorted(set(FIGTAG.findall("  ".join([r["text"] for r in rows
                                                 if not FIGCAP.match(r["text"])]))))
    return {
        "file": os.path.basename(path),
        "paragraphs": len(rows),
        "sections": len(d.sections),
        "tables": len(d.tables),
        "images": len([e for e in d.element.body.iter() if e.tag.endswith("}blip")]),
        "heading": {"l1": {"count": len(l1), "size": mode([r["size"] for r in l1]),
                           "ea": mode([r["ea"] for r in l1]), "bold": mode([r["bold"] for r in l1])},
                    "l2": {"count": len(l2), "size": mode([r["size"] for r in l2]),
                           "ea": mode([r["ea"] for r in l2]), "bold": mode([r["bold"] for r in l2])},
        "style_only": len(sh), "style_names": sorted({r["sname"] for r in sh})[:5],
        "style_samples": [r["text"][:24] for r in sh][:4]},
        "body": {"count": len(body), "code_paras": len(code), "size": mode([r["size"] for r in body]),
                 "line": mode([r["line"] for r in body]), "lineRule": mode([r["lineRule"] for r in body]),
                 "firstLineChars": mode([r["flc"] for r in body]), "ea": mode([r["ea"] for r in body])},
        "caption": {"count": len(caps), "size": mode([r["size"] for r in caps]),
                    "jc": mode([r["jc"] for r in caps])},
        "toc": {"entries": len(toc), "size": mode([r["size"] for r in toc]),
                "leader": mode([r["tab"][1] for r in toc]), "line": mode([r["line"] for r in toc]),
                "tab_pos": mode([r["tab"][0] for r in toc])},
        "sect": [{"pgnum_start": s._sectPr.find(qn("w:pgNumType")).get(qn("w:start"))
                  if s._sectPr.find(qn("w:pgNumType")) is not None else None} for s in d.sections],
        "page_field_parts": sorted(pf),
        "page_split_ok": _page_split_ok(d, z),   # 首页不同/奇偶页不同时，PAGE 域出现在多个页脚部件是合法的
        "outline_missing": [r["i"] for r in rows
                            if r["i"] not in used and is_heading(r["text"]) and r["lvl"] is None
                            and r["size"] is not None and not re.search("[0-9]\\s*$", r["text"])][:40],
        # R2 漏检面（第六轮复测）：形态命中章式标题、无大纲级别、也没写显式字号（靠样式继承）——
        # 判红按显式字号，这类段会整批漏掉。单列计数供 check 出声；不判红，防样式噪声误伤。
        "outline_inherited": [r["i"] for r in rows
                             if r["i"] not in used and is_heading(r["text"]) and r["lvl"] is None
                             and r["size"] is None and not re.search("[0-9]\\s*$", r["text"])][:40],
        "ppr_order_bad": [r["i"] for r in rows if not r["ppr_ok"]][:40],
        "counts": {"hanzi_body": sum(len(HAN.findall(r["text"])) for r in body),
                   "hanzi_all": sum(len(HAN.findall(r["text"])) for r in rows),
                   "mixed_paren": len(punct_hits(rows, strict)),
                   "double_punct": len(double_punct(rows))},
        "figures": {"captions": tags, "cited": cites,
                    "uncited": [t for t in body_tags if t not in cites],
                    "appendix_figures": len(appx_tags)},
        "cover": cover_info(d),
        "layout": layout_facts(d),
        "unrecognized": unrecognized(d, rows),
        "samples": {"mixed_paren": punct_hits(rows, strict)[:8], "double_punct": double_punct(rows)[:6],
                    "outline_missing": [r["text"][:30] for r in rows
                                        if is_heading(r["text"]) and r["lvl"] is None
                                        and r["i"] not in used][:6],
                    "outline_inherited": [r["text"][:30] for r in rows
                                          if is_heading(r["text"]) and r["lvl"] is None
                                          and r["size"] is None and r["i"] not in used][:6]},
    }


def main(argv):
    if len(argv) < 2 or argv[1] in ("-h", "--help"):
        sys.stderr.write("usage: python collect_spec.py IN.docx [-o spec.json] [--strict]" + NL)
        return 0 if len(argv) > 1 and argv[1] in ("-h", "--help") else 2
    spec = spec_of(argv[1], strict=("--strict" in argv))
    js = json.dumps(spec, ensure_ascii=False, indent=1, sort_keys=True)
    lay = spec.get("layout") or {}
    sc = lay.get("scanned") or {}
    print("SCANNED paras=%s tables=%s textboxes=%s images=%s | 版心=%s | 表宽溢出=%s 缩进异常=%s | 未识别=%s" % (
        sc.get("paragraphs"), sc.get("tables"), sc.get("textboxes"), sc.get("images"),
        lay.get("text_width"), len(lay.get("tbl_over") or []), lay.get("firstline_over"),
        (spec.get("unrecognized") or {}).get("count")))
    if "-o" in argv:
        out = argv[argv.index("-o") + 1]
        _d = os.path.dirname(os.path.abspath(out))
        if _d and not os.path.isdir(_d):
            os.makedirs(_d, exist_ok=True)
        with open(out, "w", encoding="utf-8") as f:
            f.write(js)
        sys.stderr.write("wrote " + out + NL)
    else:
        sys.stdout.write(js + NL)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))