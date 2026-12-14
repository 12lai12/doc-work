# -*- coding: utf-8 -*-
r"""生成 fixtures/ 下的合成替身样本（一条命令，幂等覆盖）。

名册回归 scripts/regress_manifest.json 的判据原本挂在作者的真实文件上（模板类 PDF、整册长文档、
扫描件 PDF、表单 docx）。真实文件带个人信息、体积大，绝不进公开仓库；换台机器名册还会因缺
样本直接跑不上。本脚本造形态等价的合成样本——只保留「会翻车的那个形态」，内容全是假信息。

每份样本模拟的翻车场景（细节另见 fixtures/README.md）：

  form-baseline.docx  表单类原件替身。翻过的车：未被动过的原件 check 误红——表格式表单前 60 段
                      同样出现「标签：」形态，封面填空线判红、连带 render 退 1。本样本的填空线用
                      连续下划线字符实现（既不是 w:u 也不是单元格下边框），collect_spec 判出
                      line_style=none，check 的正确行为是 WARN 而不是 FAIL，且 FAIL 合计 0。

  pdf-broken-xref.pdf 非标导出扫描件。形态：2 页、每页一整张位图、没有文本层、尾部 startxref
                      指向错处（pypdf 读不动）。翻过的车：坏 xref 让 pypdf 抛裸 traceback，读的人
                      顺着栈去找「文件损坏」，其实 pymupdf 打得开。正确行为：pdf 命令打
                      PYPDF_FAIL → ENGINE=fitz(fallback)、PAGES=2、TEXT_EMPTY_OR_ERR=2、退 0。
                      同一份还喂 ocr-golden（第 1 页位图里画了关键词，rapidocr 要真认得出）与
                      quick-scanned（quick 判出扫描件、退 5、不落盘）。

  resume.pdf          有文本层的普通 PDF（模板类简历形态替身，2 页、体积小）。喂 fast-convert
                      quick-convert：秒级转出可用 docx，产物 >=10KB 且抽验给出 FAIL 计数。

  sample-report.docx  整册结构文档（长文档线形态替身）：封面 + 目录（__PG__ 占位 + TOC 域）+
                      3 个带 outlineLvl 的一级标题 + 正文 + 表注 + 表格 + 页脚 PAGE 域。
                      喂 thesis-e2e 四连：check 绿 → Word 实测页数 → 按页渲图 → 越页诚实退 3。

全部内容为合成假信息（示例人员 / 示例科技有限公司 / 某某大学（示例）），不含任何真实个人信息。

用法：
    python tools/make_fixtures.py               生成到仓库 fixtures/
    python tools/make_fixtures.py --dir 目录     生成到别处（试跑/自检）
    python tools/make_fixtures.py --check        只验不改（缺样本即 FAIL）

退出码：0 形态断言全过；1 有断言失败或生成异常；3 缺依赖（打印装库指引，不猜固定路径）。
自证契约：逐份打印页数/字节数/形态计数，末尾 PASS/FAIL 合计；断言没过就是 FAIL，不静默通过。
"""
import argparse, json, os, re, sys, zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.normpath(os.path.join(HERE, ".."))
FIX_DEFAULT = os.path.join(REPO, "fixtures")
MANIFEST = os.path.join(REPO, "scripts", "regress_manifest.json")
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding="utf-8")
    except Exception:
        pass

# 样本内容全假：无真实姓名/电话/邮箱/校名/地名，也无任何真实项目词
KEYWORD = "示例扫描件"          # ocr-golden 格 file_contains 的关键词，两处必须一致
ORG = "示例科技有限公司"
SCHOOL = "某某大学（示例）"
PERSON = "示例人员"
EN_PERSON = "EXAMPLE PERSON"
SIZE_CAP = 1024 * 1024          # 全部样本合计体积上限
# 回扫禁词：只写通用文档类型词，命中就说明样本是从某个真实文件抄来的。
# 原项目的专有题材词与人名不放这里——把它们写进公开仓库本身就是在指称来源项目。
# 真实姓名也挡得住：样本内容只可能来自上面几个占位常量和代码字面量。
BANNED = ("协议", "鉴定表", "成绩单", "开题", "课题", "设计说明书")

CHECKS = []


def say(name, ok, detail=""):
    CHECKS.append((name, bool(ok)))
    print("%-4s %-52s %s" % ("PASS" if ok else "FAIL", name, detail))


def note(name, detail):
    print("NOTE %-52s %s" % (name, detail))


def _libs_dir():
    r"""PDF 扩展库目录：DOC_WORK_LIBS → 仓库 libs/ → 逐级向上的 工具/doc-pylibs。
    找不到返回 None（用解释器自身 site-packages）。与 docwk.py 同口径，不写死盘符。"""
    for v in (os.environ.get("DOC_WORK_LIBS") or "").split(os.pathsep):
        v = v.strip()
        if v and os.path.isdir(v):
            return os.path.normpath(v)
    c = os.path.join(REPO, "libs")
    if os.path.isdir(c):
        return c
    d = HERE
    for _ in range(8):
        d = os.path.dirname(d)
        c = os.path.join(d, "工具", "doc-pylibs")
        if os.path.isdir(c):
            return c
    return None


LIBS = _libs_dir()
if LIBS and LIBS not in sys.path:
    sys.path.insert(0, LIBS)
SCRIPTS = os.path.join(REPO, "scripts")
if os.path.isdir(SCRIPTS) and SCRIPTS not in sys.path:
    sys.path.append(SCRIPTS)


def _missing(pkg, why):
    sys.stderr.write("缺库 %s（本脚本用它%s）。\n" % (pkg, why))
    sys.stderr.write("补法一：pip install --target 某目录 %s，然后把该目录路径放进环境变量 DOC_WORK_LIBS。\n" % pkg)
    sys.stderr.write("补法二：按 references/environment.md 的「常驻库包」配方重装一整套。\n")
    sys.stderr.write("本脚本不猜固定路径；当前解析到的库目录 = %s（None 表示只用解释器 site-packages）。\n" % LIBS)
    sys.exit(3)


def _imp(pkg, why, required=True):
    try:
        return __import__(pkg)
    except ImportError:
        if required:
            _missing(pkg, why)
        return None


# ---------------------------------------------------------------- docx 底座
# 手写 pPr/rPr/tblPr 子元素最容易翻车的就是定序：乱序 Word 静默忽略（大纲级别、行距不生效）。
# 这里按 ECMA-376 顺序插；能 import 到 collect_spec.ORDER 就以它为准，保持一处真相。
ORDER_FALLBACK = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
                  "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
                  "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
                  "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
                  "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
                  "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
                  "sectPr", "pPrChange"]
TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
               "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
               "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription"]

_ORD = None


def _ord():
    global _ORD
    if _ORD is None:
        try:
            import collect_spec
            _ORD = [x.split(":")[1] for x in collect_spec.ORDER]
        except Exception:
            _ORD = list(ORDER_FALLBACK)
    return _ORD


def ins(seq, el, order):
    """把 el 插进 seq：放到第一个序号比它大的兄弟之前（同名旧元素由调用方负责不重复）。"""
    name = el.tag.split("}")[-1]
    want = order.index(name) if name in order else 10 ** 6
    for ch in list(seq):
        cn = ch.tag.split("}")[-1]
        if cn in order and order.index(cn) > want:
            ch.addprevious(el)
            return el
    seq.append(el)
    return el



# ---------------------------------------------------------------- 样本一：表单 docx
BLANK = "\uff3f" * 12   # 连续下划线字符：原件的填空形态，既不写 w:u 也不写单元格边框


def build_form(x, out):
    """表单类原件替身。判据要的形态：前 60 段有 >=2 个「标签：」→ 封面判为 detected；填空线是
    连续下划线字符 → line_style=none → check 出 WARN（表单类不许判红）；另有大纲级别分明的
    标题和一张表级边框的表格。"""
    doc = x.docx.Document()
    x.page_a4(doc)
    x.para(doc, "示例人员情况登记表（合成样本）", size=16, ea="黑体", bold=True, center=True)
    x.para(doc, "单位：" + ORG + "　　编号：A-0001", size=12)
    for lab in ("示例人员", "示例岗位", "示例部门"):
        x.para(doc, lab + "：" + BLANK, size=12)
    x.para(doc, "填表日期：" + BLANK, size=12)
    x.para(doc, "第1节 示例考核项", size=14, ea="黑体", bold=True, outline=0)
    x.para(doc, "下面这张表是表单类文档的常见形态：列宽写在 tblGrid 上，框线走表级样式。",
           size=12, first_chars=200)
    x.para(doc, "表1-1 示例考核项（全部为合成数据）", size=10.5, bold=True, center=True)
    x.table(doc, ["项目", "示例值甲", "示例值乙", "备注"],
            [["示例项A", "10", "20", "占位"],
             ["示例项B", "30", "40", "占位"],
             ["示例项C", "50", "60", "占位"]],
            [2100, 2100, 2100, 2000])
    x.para(doc, "第2节 示例说明", size=14, ea="黑体", bold=True, outline=0)
    x.para(doc, "2.1 填表要求", size=12, ea="黑体", bold=True, outline=1)
    x.para(doc, "本段为占位正文，用来占住表单原件常见的一段说明文字，不含真实信息。",
           size=12, first_chars=200)
    p = x.para(doc, "审核意见：", size=12)
    x.blank_run(p, BLANK, size=12)
    doc.save(out)
    return doc


# ---------------------------------------------------------------- 样本二：整册 docx
def build_report(x, out):
    """长文档（整册结构形态）替身：封面 + TOC 域目录 + 3 个一级标题 + 正文缩进 + 表注 + 表格 +
    页脚 PAGE 域。整册四连（check 绿 / Word 量页 / 按页渲图 / 越页退 3）全挂这份。"""
    doc = x.docx.Document()
    sec = x.page_a4(doc, margin=1700)
    tw = sec.page_width.twips - 3400
    x.para(doc, "示例技术报告", size=22, ea="黑体", bold=True, center=True)
    x.para(doc, "（合成样本，仅用于回归判据，不含任何真实信息）", size=10.5, center=True)
    x.para(doc, "", size=12)
    for lab in ("示例人员", "示例学号", "示例单位", "示例指导教师", "完成时间"):
        p = x.para(doc, lab + "：", size=14)
        x.blank_run(p, "\u3000" * 10, size=14, underline=True)   # 封面填空：空格加真下划线
    x.para(doc, "", page_break=True)
    x.para(doc, "目次", size=16, ea="黑体", bold=True, center=True)
    ptoc = x.para(doc, "", size=12)
    x.field(ptoc, ' TOC \\o "1-2" \\h \\z \\u ', result="见下")
    for txt, pg in (("第1章 示例概述", "1"), ("1.1 示例范围", "1"),
                    ("第2章 示例方法", "2"), ("2.1 示例数据", "2"),
                    ("第3章 示例结论", "3"), ("参考文献", "4")):
        p = x.para(doc, "", size=12)
        p.paragraph_format.tab_stops.add_tab_stop(x.Twips(tw), x.TAB_R, x.TAB_DOT)
        x.blank_run(p, txt + "\t" + pg, size=12)
    x.para(doc, "摘要", size=14, ea="黑体", bold=True, outline=0, page_break=True)
    x.para(doc, "本报告为程序生成的合成样本，用来把整册四连判据跑在同形态的替身上。",
           size=12, first_chars=200)
    x.para(doc, "关键词：示例；合成样本；回归", size=12)
    x.para(doc, "第1章 示例概述", size=16, ea="黑体", bold=True, outline=0, page_break=True)
    x.para(doc, "1.1 示例范围", size=13, ea="黑体", bold=True, outline=1)
    for i in range(3):
        x.para(doc, "占位正文%s：让大纲级别与首行缩进两项判据有对象可量，不追求篇幅。" % (i + 1),
               size=12, first_chars=200, line=360)
    x.para(doc, "第2章 示例方法", size=16, ea="黑体", bold=True, outline=0, page_break=True)
    x.para(doc, "2.1 示例数据", size=13, ea="黑体", bold=True, outline=1)
    x.para(doc, "下面给一张常规表，检验表格宽度与表注识别两条不变式。", size=12, first_chars=200)
    x.para(doc, "表2-1 示例参数（合成数据）", size=10.5, bold=True, center=True)
    x.table(doc, ["编号", "参数甲", "参数乙", "结论"],
            [["示例1", "1.0", "2.0", "占位"], ["示例2", "3.0", "4.0", "占位"]],
            [2000, 2000, 2000, 2000])
    x.para(doc, "第3章 示例结论", size=16, ea="黑体", bold=True, outline=0, page_break=True)
    for i in range(4):
        x.para(doc, "结论占位%s：这段只为让文档跨页，按页渲图与越页判据才有东西可数。" % (i + 1),
               size=12, first_chars=200, line=360)
    x.para(doc, "参考文献", size=14, ea="黑体", bold=True, outline=0, page_break=True)
    x.para(doc, "[1] 示例出版社. 示例手册. 2099.", size=12)
    fp = sec.footer.paragraphs[0] if sec.footer.paragraphs else sec.footer.add_paragraph()
    fp.alignment = x.CENTER
    x.field(fp, " PAGE ")
    doc.save(out)
    return doc


# ---------------------------------------------------------------- 样本三：文本层 PDF
A4 = (595, 842)


def write_lines(pg, lines, x=64, y0=110, size=11, font="china-s"):
    """逐行写文本层（内置 CJK 字体，不嵌字体文件才压得住体积）。lines 元素是 (文本, 字号)。"""
    y = y0
    for txt, sz in lines:
        if txt:
            pg.insert_text((x, y), txt, fontname=font, fontsize=sz or size)
        y += (sz or size) * 2.1
    return y


def build_resume(x, out):
    """有文本层的简历形态 PDF，2 页。内容全占位：无真实姓名/电话/邮箱/校名/地名。"""
    doc = x.fitz.open()
    p1 = doc.new_page(width=A4[0], height=A4[1])
    write_lines(p1, [(EN_PERSON, 20),
                     (PERSON + " - 示例岗位", 14),
                     ("--------------------", 11),
                     ("求职意向：示例岗位（合成占位）", 11),
                     ("期望城市：示例市", 11),
                     ("", 6),
                     ("教育背景", 14),
                     (SCHOOL + "　示例专业　20XX-20XX", 11),
                     ("主修：示例课程甲、示例课程乙、示例课程丙", 11),
                     ("", 6),
                     ("实践经历", 14),
                     (ORG + "　示例部门", 11),
                     ("负责示例流程的占位描述，不含任何真实项目信息。", 11),
                     ("参与示例项目的占位描述，产出为合成数据。", 11),
                     ("", 6),
                     ("技能", 14),
                     ("示例工具甲：熟练；示例工具乙：一般", 11)])
    p2 = doc.new_page(width=A4[0], height=A4[1])
    write_lines(p2, [("证书与自评（占位）", 14),
                     ("示例证书一级、示例证书二级", 11),
                     ("", 6),
                     ("自我评价", 14),
                     ("本文件由 tools/make_fixtures.py 合成，只用于回归判据，", 11),
                     ("全部内容为占位假信息，不含真实个人信息。", 11)])
    doc.save(out, garbage=3, deflate=True)
    n = doc.page_count
    doc.close()
    return n


# ---------------------------------------------------------------- 样本四：坏 xref 扫描件
def raster_page(fitz, lines, dpi=200, quality=72):
    """先把中文画进一个带文本层的页，再光栅化成 JPEG——位图里的中文是打印体、大字号、纯黑白，
    rapidocr 认得出；而最终交付的扫描件页本身没有文本层。"""
    src = fitz.open()
    pg = src.new_page(width=A4[0], height=A4[1])
    write_lines(pg, lines, x=60, y0=150, size=30)
    pix = pg.get_pixmap(dpi=dpi)
    img = pix.tobytes("jpeg", jpg_quality=quality)
    src.close()
    return img


def build_scan(x, out):
    """2 页扫描件 + 坏 xref：整页 JPEG 塞进空白页（无文本层），存盘后把尾部 startxref 的数字
    改成非数字——pypdf 当场读崩，pymupdf 靠重建交叉表兜住。这就是当年翻车的形态。"""
    fitz = x.fitz
    doc = fitz.open()
    pages = [[(KEYWORD, 44), ("", 12),
              ("示例单位：" + ORG, 28),
              ("示例事项：占位事项甲", 28),
              ("占位编号 A-0001", 28),
              ("本页为位图，没有文本层。", 24),
              ("以下两行是扫描件常见的占位内容。", 24)],
             [("第二页 占位内容", 34), ("", 12),
              ("示例人员 签署栏（占位）", 28),
              ("示例日期 20XX-XX-XX", 28),
              ("本页同样没有文本层。", 26)]]
    for lines in pages:
        img = raster_page(fitz, lines)
        pg = doc.new_page(width=A4[0], height=A4[1])
        pg.insert_image(pg.rect, stream=img)
    tmp = out + ".tmp"
    doc.save(tmp, garbage=3, deflate=True)
    doc.close()
    raw = open(tmp, "rb").read()
    os.remove(tmp)
    hits = list(re.finditer(rb"startxref\s*(\d+)\s*%%EOF", raw))
    if not hits:
        raise RuntimeError("产物尾部没有 startxref…%%EOF，形态不对，别硬发")
    h = hits[-1]
    real = int(h.group(1))
    width = h.end(1) - h.start(1)
    n = len(raw)
    # 候选坏法（按最接近真实导出件的顺序试）：把 startxref 的数字改成非数字（长度不变、
    # 文件其余字节一个不动）→ 截掉尾部 → 再把数字改成指进对象区的错值。
    # 只改数字不删结构是最干净的坏 xref：pypdf 直接抛，pymupdf 靠重建交叉表照样读得动。
    cands = [("尾部 startxref 数字改非数字",
              raw[:h.start(1)] + b"0000nx"[:width].ljust(width, b"0") + raw[h.end(1):]),
             ("截掉尾部 startxref+%%EOF", raw[:h.start()].rstrip() + b"\n%%EOF\n"),
             ("startxref 指进对象区错值",
              raw[:h.start(1)] + str(max(1, n // 3)).rjust(width, "0")[:width].encode() + raw[h.end(1):])]
    pypdf = _imp("pypdf", "现场确认 pypdf 读不动这份坏 xref", required=False)
    probe = out + ".probe"
    picked = None
    for label, blob in cands:
        open(probe, "wb").write(blob)
        try:
            d = fitz.open(probe)
            ok = d.page_count == 2 and all(not (d[i].get_text() or "").strip() for i in range(2))
            d.close()
        except Exception:
            ok = False
        if not ok:
            continue
        err = pypdf_reads(pypdf, probe) if pypdf is not None else "本机无 pypdf，只验了 pymupdf 侧"
        if pypdf is None or err:
            picked = (label, err)
            os.replace(probe, out)
            break
    if os.path.exists(probe):
        os.remove(probe)
    if picked is None:
        raise RuntimeError("三种坏法都没能让 pypdf 崩而 pymupdf 稳——形态不成立，别硬发")
    return real, picked[0], picked[1]


# ---------------------------------------------------------------- 形态自检
def pdf_shape(fitz, path):
    d = fitz.open(path)
    chars = [len((d[i].get_text() or "").strip()) for i in range(d.page_count)]
    imgs = [len(d[i].get_images(full=True)) for i in range(d.page_count)]
    n = d.page_count
    d.close()
    return n, chars, imgs


def pypdf_reads(pypdf, path):
    """返回 None 表示 pypdf 读通了（那这份扫描件就没造出翻车形态），否则返回异常类型名。"""
    try:
        rd = pypdf.PdfReader(path)
        _ = len(rd.pages)
        for pg in rd.pages:
            pg.extract_text()
    except Exception as e:
        return type(e).__name__
    return None


def cover_shape(docx, path):
    d = docx.Document(path)
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph
    paras = []

    def walk(e):
        for ch in e.iterchildren():
            tag = ch.tag.split("}")[-1]
            if tag == "p":
                paras.append(Paragraph(ch, d))
            elif tag in ("tbl", "tr", "tc", "sdt", "sdtContent"):
                walk(ch)

    walk(d.element.body)
    head = paras[:60]
    labels = sum(1 for p in head
                 if re.match(r"^[\u4e00-\u9fa5A-Za-z][\u4e00-\u9fa5A-Za-z \u3000]{0,11}[：:]",
                             (p.text or "").strip()))
    us = sum(1 for p in head if p._p.find(".//" + qn("w:u")) is not None)
    border = False
    for tbl in d.tables:
        for row in tbl.rows:
            for cell in row.cells:
                tcPr = cell._tc.find(qn("w:tcPr"))
                tcb = tcPr.find(qn("w:tcBorders")) if tcPr is not None else None
                for side in (tcb.findall(qn("w:bottom")) if tcb is not None else []):
                    if side.get(qn("w:val")) not in (None, "nil", "none"):
                        border = True
    h1 = h2 = 0
    for p in d.paragraphs:
        pp = p._p.find(qn("w:pPr"))
        ol = pp.find(qn("w:outlineLvl")) if pp is not None else None
        if ol is not None:
            v = ol.get(qn("w:val"))
            if v == "0":
                h1 += 1
            elif v == "1":
                h2 += 1
    instr = flds = 0
    page_parts = []
    texts = []
    z = zipfile.ZipFile(path)
    for nm in z.namelist():
        if not (nm.startswith("word/") and nm.endswith(".xml")):
            continue
        body = z.read(nm).decode("utf-8", "ignore")
        flat = re.sub(r"<[^>]+>", " ", body)
        texts.append(flat)
        if re.search(r"<w:instrText[^>]*>[^<]*\bPAGE\b", body):
            page_parts.append(nm)
        if nm == "word/document.xml":
            instr = len(re.findall(r"<w:instrText[^>]*>[^<]*\bPAGE\b", body))
            flds = len(re.findall(r"<w:instrText[^>]*>\s*TOC", body))
    z.close()
    return {"paras": len(paras), "labels": labels, "u_in_60": us, "cell_border": border,
            "h1": h1, "h2": h2, "tables": len(d.tables), "page_parts": page_parts,
            "toc_field": flds, "page_field": instr, "text": " ".join(texts)}


def ocr_reads(fitz, path, needle, dpi=200):
    """真跑一遍 OCR：扫描件替身若认不出关键词，名册的 file_contains 就是空话。"""
    RapidOCR = None
    try:
        from rapidocr import RapidOCR
    except Exception:
        try:
            from rapidocr_onnxruntime import RapidOCR   # 旧包名
        except Exception:
            pass
    if RapidOCR is None:
        return None
    eng = RapidOCR()
    d = fitz.open(path)
    png = path + ".p01.png"
    d[0].get_pixmap(dpi=dpi).save(png)
    d.close()
    res = eng(png)
    os.remove(png)
    got = getattr(res, "txts", None)
    if got is None and isinstance(res, tuple) and res:
        res = res[0]
    texts = list(got) if got is not None else [r[1] for r in (res or []) if isinstance(r, (list, tuple)) and len(r) > 1]
    lines = [str(x) for x in texts if str(x).strip()]
    return needle in "".join(lines), len(lines), " / ".join(lines)[:150]


# ---------------------------------------------------------------- 主流程
class Kit:
    def __init__(self, fitz, docx):
        self.fitz, self.docx = fitz, docx
        from docx.shared import Pt, Mm, Twips
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
        from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
        self.Pt, self.Mm, self.Twips = Pt, Mm, Twips
        self.qn, self.OxmlElement = qn, OxmlElement
        self.CENTER = WD_ALIGN_PARAGRAPH.CENTER
        self.TAB_R, self.TAB_DOT = WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS

    def el(self, tag, **attrs):
        e = self.OxmlElement("w:" + tag)
        for k, v in attrs.items():
            e.set(self.qn("w:" + k), str(v))
        return e

    def page_a4(self, doc, margin=1800):
        s = doc.sections[0]
        s.page_width, s.page_height = self.Mm(210), self.Mm(297)
        s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = self.Twips(margin)
        return s

    def para(self, doc, text="", size=12, ea="宋体", bold=False, center=False, outline=None,
             first_chars=None, line=None, page_break=False):
        p = doc.add_paragraph()
        pp = p._p.get_or_add_pPr()
        if page_break:
            ins(pp, self.el("pageBreakBefore"), _ord())
        if text:
            r = p.add_run(text)
            r.font.size = self.Pt(size)
            r.font.bold = bold
            r._element.get_or_add_rPr().get_or_add_rFonts().set(self.qn("w:eastAsia"), ea)
        if center:
            ins(pp, self.el("jc", val="center"), _ord())
        if line:
            ins(pp, self.el("spacing", line=int(line), lineRule="exact"), _ord())
        if first_chars:
            ind = self.el("ind", firstLineChars=int(first_chars))
            ind.set(self.qn("w:firstLine"), str(int(first_chars * size * 20 / 100)))
            ins(pp, ind, _ord())
        if outline is not None:
            ins(pp, self.el("outlineLvl", val=int(outline)), _ord())
        return p

    def blank_run(self, p, text, size=12, ea="宋体", underline=False):
        r = p.add_run(text)
        r.font.size = self.Pt(size)
        rp = r._element.get_or_add_rPr()
        rp.get_or_add_rFonts().set(self.qn("w:eastAsia"), ea)
        if underline:
            ins(rp, self.el("u", val="single"),
                ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
                 "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
                 "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
                 "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign"])
        return r

    def table(self, doc, header, rows, widths):
        """顶层表：列宽写进 tblGrid（collect_spec 量的就是 gridCol 之和），框线只给表级
        tblBorders——不给单元格下边框，免得把原件没有的形态写进样本。"""
        t = doc.add_table(rows=1 + len(rows), cols=len(header))
        t.autofit = False
        grid = t._tbl.find(self.qn("w:tblGrid"))
        for gc, w in zip(grid.findall(self.qn("w:gridCol")), widths):
            gc.set(self.qn("w:w"), str(int(w)))
        ins(t._tbl.tblPr, self.el("tblW", w=int(sum(widths)), type="dxa"), TBLPR_ORDER)
        ins(t._tbl.tblPr, self.el("tblLayout", type="fixed"), TBLPR_ORDER)
        tb = self.OxmlElement("w:tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            tb.append(self.el(side, val="single", sz="4", color="000000"))
        ins(t._tbl.tblPr, tb, TBLPR_ORDER)
        for j, h in enumerate(header):
            r = t.rows[0].cells[j].paragraphs[0].add_run(str(h))
            r.font.bold = True
            r.font.size = self.Pt(10.5)
        for i, row in enumerate(rows, 1):
            for j, v in enumerate(row):
                r = t.rows[i].cells[j].paragraphs[0].add_run(str(v))
                r.font.size = self.Pt(10.5)
        return t

    def field(self, p, instr, result="1"):
        """段落里放真域（PAGE / TOC），不是手打数字——量页与目录回填都只认域。"""
        r = p.add_run()
        it = self.OxmlElement("w:instrText")
        it.set(self.qn("xml:space"), "preserve")
        it.text = instr
        tt = self.OxmlElement("w:t")
        tt.text = result
        for e in (self.el("fldChar", fldCharType="begin"), it,
                  self.el("fldChar", fldCharType="separate"), tt,
                  self.el("fldChar", fldCharType="end")):
            r._element.append(e)
        r.font.size = self.Pt(10.5)
        return r



def build_formulas(out_dir, path):
    r"""造「带公式且缓存新鲜」的合成 Excel 样本：openpyxl 写公式形态（无缓存），再经真 Excel 重算存副本——
    openpyxl 写不出缓存值，伪造会让名册 recalc 两格的「缓存与重算一致」判据失真，所以宁缺勿假：
    没有 Excel COM 或 pwsh 的机器不出这份文件，名册两格按缺样本 SKIP。"""
    import subprocess, shutil as _sh
    o = _imp("openpyxl", "写公式形态 xlsx", required=False)
    if o is None:
        note("造 sample-formulas.xlsx", "本机无 openpyxl，跳过")
        return None
    raw = os.path.join(out_dir, "_raw_formulas.xlsx")
    wb = o.Workbook()
    ws = wb.active
    ws.title = "示例公式"
    ws["A1"], ws["A2"] = 2, 3
    ws["A3"] = "=A1+A2"
    ws["B1"] = "=SUM(A1:A2)*2"
    ws["B2"] = "=A1*10"
    wb.save(raw)
    ps = _sh.which("pwsh") or _sh.which("powershell")
    ps1 = os.path.join(REPO, "scripts", "xlsx_recalc.ps1")
    if not (ps and os.path.exists(ps1)):
        os.remove(raw)
        note("造 sample-formulas.xlsx", "本机无 Excel COM/pwsh，跳过（名册 recalc 两格按缺样本 SKIP）")
        return None
    try:
        rc = subprocess.run([ps, "-NoProfile", "-File", ps1, "-Path", raw, "-Out", path],
                            capture_output=True, timeout=300).returncode
    except Exception:
        rc = 9
    os.remove(raw)
    if rc != 0 or not os.path.exists(path):
        note("造 sample-formulas.xlsx", "Excel 重算失败（rc=%s），不出货" % rc)
        return None
    return path


def gen(out):
    os.makedirs(out, exist_ok=True)
    pymupdf = _imp("pymupdf", "造纯图像 PDF、光栅化位图、回读页数与文本层")
    if not hasattr(pymupdf, "open"):
        pymupdf = _imp("fitz", "同上")
    x = Kit(pymupdf, _imp("docx", "造两份合成 docx"))
    jobs = []
    for name, fn in (("form-baseline.docx", build_form), ("sample-report.docx", build_report),
                     ("resume.pdf", build_resume), ("pdf-broken-xref.pdf", build_scan)):
        p = os.path.join(out, name)
        fn(x, p)
        jobs.append((name, p))
    xp = build_formulas(out, os.path.join(out, "sample-formulas.xlsx"))
    if xp:
        jobs.append(("sample-formulas.xlsx", xp))
    return pymupdf, x, jobs


def verify(out, pymupdf, pypdf):
    docx = _imp("docx", "回读 docx 形态")
    files = ["form-baseline.docx", "sample-report.docx", "resume.pdf", "pdf-broken-xref.pdf"]
    total = 0
    present = 0
    for f in files:
        p = os.path.join(out, f)
        if not os.path.exists(p):
            say("样本在场 " + f, False, "缺文件——去掉 --check 重跑")
            continue
        present += 1
        kb = os.path.getsize(p)
        total += kb
        note("体积 " + f, "%.1f KB" % (kb / 1024.0))
    say("四份主样本齐活", present == len(files), "在场 %d/%d 合计 %.1f KB" % (present, len(files), total / 1024.0))
    p = os.path.join(out, "sample-formulas.xlsx")
    if os.path.exists(p):
        note("体积 sample-formulas.xlsx", "%.1f KB" % (os.path.getsize(p) / 1024.0))
        o = _imp("openpyxl", "回读 xlsx 形态", required=False)
        if o:
            wf = o.load_workbook(p)
            wv = o.load_workbook(p, data_only=True)
            s = wf.active
            vals = {c: wv[s.title][c].value for c in ("A3", "B1", "B2")}
            say("sample-formulas.xlsx 公式带新鲜缓存",
                vals.get("A3") == 5 and vals.get("B1") == 10 and vals.get("B2") == 20 and str(s["A3"].value).startswith("="),
                "A3=%s B1=%s B2=%s" % (vals.get("A3"), vals.get("B1"), vals.get("B2")))
    else:
        note("sample-formulas.xlsx", "不在场（生成需 Excel COM）；名册 recalc 两格将按缺样本 SKIP")
    say("总体积 <=1MB", total <= SIZE_CAP, "合计 %.1f KB / 上限 1024 KB" % (total / 1024.0))

    p = os.path.join(out, "resume.pdf")
    if os.path.exists(p):
        n, ch, im = pdf_shape(pymupdf, p)
        say("resume.pdf 有文本层且 2 页", n == 2 and all(c > 0 for c in ch),
            "页数=%s 每页字数=%s" % (n, ch))
    p = os.path.join(out, "pdf-broken-xref.pdf")
    if os.path.exists(p):
        n, ch, im = pdf_shape(pymupdf, p)
        say("broken-xref 2 页、无文本层、整页位图",
            n == 2 and all(c == 0 for c in ch) and all(v >= 1 for v in im),
            "页数=%s 每页字数=%s 每页图数=%s" % (n, ch, im))
        raw = open(p, "rb").read()
        m = re.search(rb"startxref\s*(\S+)\s*%%EOF\s*$", raw)
        tok = m.group(1) if m else b""
        good = tok.isdigit() and raw[int(tok):int(tok) + 4] == b"xref"
        say("尾部 startxref 指针确实是坏的", bool(tok) and not good,
            "startxref=%s 而 xref 关键字在 %s" % (tok.decode("ascii", "ignore"), raw.rfind(b"\nxref")))
        if pypdf is not None:
            err = pypdf_reads(pypdf, p)
            say("pypdf 对这份产物读不动", err is not None, "异常=%s" % (err or "pypdf 竟然读通了"))
        else:
            note("pypdf 回读", "本机没有 pypdf：没验到「pypdf 读不动」这一形态（名册该格靠 pymupdf 兜底）")
        got = ocr_reads(pymupdf, p, KEYWORD)
        if got is None:
            note("rapidocr 回读", "本机没有 rapidocr：没验关键词是否真认得出")
        else:
            ok, nl, preview = got
            say("OCR 认得出关键词 " + KEYWORD, ok, "第1页行数=%s 识别=%s" % (nl, preview))

    for f, need_h1, mode in (("form-baseline.docx", 2, "none"), ("sample-report.docx", 3, "rule")):
        p = os.path.join(out, f)
        if not os.path.exists(p):
            continue
        s = cover_shape(docx, p)
        note("形态 " + f, "段=%s 标签行=%s 一级=%s 二级=%s 表=%s PAGE部件=%s TOC域=%s" % (
             s["paras"], s["labels"], s["h1"], s["h2"], s["tables"], s["page_parts"], s["toc_field"]))
        say("%s 一级标题>=%d 且有表格" % (f, need_h1), s["h1"] >= need_h1 and s["tables"] >= 1,
            "一级=%s 表格=%s" % (s["h1"], s["tables"]))
        say("%s 封面标签行>=2" % f, s["labels"] >= 2, "标签行=%s" % s["labels"])
        hits = [w for w in BANNED if w in s["text"]]
        say("%s 无原项目词" % f, not hits, "命中=%s" % ("、".join(hits)) if hits else "回扫干净")
        if mode == "none":
            say("form-baseline 填空线判 none（check 该 WARN 不该 FAIL）",
                s["labels"] >= 2 and s["u_in_60"] == 0 and not s["cell_border"],
                "前60段w:u=%s 单元格下边框=%s" % (s["u_in_60"], s["cell_border"]))
        else:
            say("sample-report 封面用真下划线", s["u_in_60"] >= 1, "前60段w:u=%s" % s["u_in_60"])
            say("sample-report PAGE 域恰在 1 个部件", len(s["page_parts"]) == 1, "%s" % (s["page_parts"],))
            say("sample-report 目录是 TOC 域", s["toc_field"] >= 1, "TOC域=%s" % s["toc_field"])

    for f in ("resume.pdf", "pdf-broken-xref.pdf"):
        p = os.path.join(out, f)
        if not os.path.exists(p):
            continue
        d = pymupdf.open(p)
        txt = " ".join((d[i].get_text() or "") for i in range(d.page_count))
        d.close()
        hits = [w for w in BANNED + ("@", "1380000", "1390000") if w in txt]
        say("%s 文本层无原项目词与联系方式" % f, not hits, "命中=%s" % hits if hits else "回扫干净")

    mf = MANIFEST
    if os.path.exists(mf):
        blob = open(mf, encoding="utf-8").read()
        refs = sorted(set(re.findall(r"\{FIX\}/([\w.\-]+)", blob)))
        miss = [r for r in refs if not os.path.exists(os.path.join(out, r))]
        say("名册引用的样本全部在场", bool(refs) and not miss, "引用=%s 缺=%s" % (refs, miss))
        kw = re.findall(r"p01\.txt::([^\x22\\\\]+)", blob)   # \x22 = 双引号，避开串内引号
        say("名册 OCR 关键词与本脚本一致", kw == [KEYWORD], "名册=%s 本脚本=%s" % (kw, KEYWORD))
        stale = [w for w in BANNED if w in blob]
        say("名册无原项目指称", not stale, "命中=%s" % stale if stale else "origin 已中性化")
        cells = json.loads(blob)["cells"]
        nocap = [c["id"] for c in cells
                 if c["id"] != "assertions-bite" and not (c.get("requires") or {}).get("caps")]
        say("除自证格外每格都标 requires.caps", not nocap, "未标=%s" % nocap)
        known = {"word", "kit", "soffice", "pymupdf", "pdf2docx", "pypdf", "rapidocr",
                 "python_docx", "openpyxl", "python_pptx", "excel"}
        used = sorted({x for c in cells for cap in (c.get("requires") or {}).get("caps", []) for x in cap.split("|") if x})   # 复合写法 kit|pymupdf 拆开对账（_cap 同口径）
        bad = [c for c in used if c not in known]
        say("requires.caps 全在能力表内", not bad, "不认识=%s 已标=%s" % (bad, used))
    else:
        say("名册对账", False, "找不到 %s" % mf)


def main(argv=None):
    ap = argparse.ArgumentParser(description="生成 doc-work 脱敏合成样本，并做形态自检")
    ap.add_argument("--dir", default=FIX_DEFAULT, help="样本输出目录，默认仓库 fixtures/")
    ap.add_argument("--check", action="store_true", help="只验不改；缺样本即 FAIL")
    a = ap.parse_args(argv)
    out = os.path.abspath(a.dir)
    print("库目录=%s 样本目录=%s" % (LIBS or "解释器 site-packages", out))
    if a.check:
        pymupdf = _imp("pymupdf", "回读 PDF 形态")
    else:
        pymupdf, _x, jobs = gen(out)
        for name, p in jobs:
            if p.lower().endswith(".pdf"):
                n, ch, im = pdf_shape(pymupdf, p)
                note("产出 " + name, "页数=%s 每页字数=%s 每页图数=%s 字节=%d" % (n, ch, im, os.path.getsize(p)))
            else:
                note("产出 " + name, "字节=%d" % os.path.getsize(p))
    pypdf = _imp("pypdf", "验坏 xref 是否真让 pypdf 读不动", required=False)
    verify(out, pymupdf, pypdf)
    bad = sum(1 for _n, ok in CHECKS if not ok)
    print("---- 形态断言 共 %d 项 FAIL %d" % (len(CHECKS), bad))
    if bad:
        sys.stderr.write("有形态没过：别拿这些样本去跑名册，先修生成器或补依赖\n")
        return 1
    print("样本形态全部自证通过；接着跑 docwk.py regress --full --strict 对账")
    return 0


if __name__ == "__main__":
    sys.exit(main())
