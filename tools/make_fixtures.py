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

  fill-badmode / fill-emptyold / fill-badpara.json + toc-samerun.docx（配 toc-samerun-
                      pages.json）  第 10 份外部评测 F3/F4 反形态（2026-12-17）：三种带病 packs
                      与「标题与 __PG__ 同 run」的目录段。正确行为分别是退 1 报「未知 mode」/
                      退 1 报「frag 空 old」/ 退 1 报「para 非数值」/ 全 miss 退 1 不写文件——
                      旧码全部静默产绿或裸栈。

全部内容为合成假信息（示例人员 / 示例科技有限公司 / 某某大学（示例）），不含任何真实个人信息。

用法：
    python tools/make_fixtures.py               生成到仓库 fixtures/
    python tools/make_fixtures.py --dir 目录     生成到别处（试跑/自检）
    python tools/make_fixtures.py --check        只验不改（缺样本即 FAIL）

退出码：0 形态断言全过；1 有断言失败或生成异常；3 缺依赖（打印装库指引，不猜固定路径）。
自证契约：逐份打印页数/字节数/形态计数，末尾 PASS/FAIL 合计；断言没过就是 FAIL，不静默通过。
"""
import argparse, json, os, re, sys, zipfile
# 本脚本稍后会 import 技能内模块（collect_spec / docx_helpers 等），不置禁用位就在 scripts/ 下长 __pycache__
# ——与 v0.1.5 修掉的那批同源（py_compile 与顶层 import 都无视 PYTHONDONTWRITEBYTECODE 之外的写法），
# 满档名册的 pycache-hygiene 格会把它撞红。置两位：本进程不写，派生子进程也不写。
sys.dont_write_bytecode = True
os.environ["PYTHONDONTWRITEBYTECODE"] = "1"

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


# ---------------------------------------------------------------- 样本三之补：带书签 PDF / 形态错的 packs
# （2026-12-16 第八份外部评测 P1-1/P2-2：toc-from-pdf 两条路、fill --packs 两种形态错，名册此前零覆盖）
def build_bookmarked(x, out):
    """三级书签的 2 页 PDF（有书签侧样本）：先按 build_resume 造同形态文本层，再挂书签另存。
    dest 走 /A<<GoTo/D[… 0 R]>> 形态——正是旧解析器只认 /Dest 时会全空页码的那种。"""
    tmp = out + '.plain'
    n = build_resume(x, tmp)
    doc = x.fitz.open(tmp)
    doc.set_toc([[1, '第 1 章 示例', 1], [2, '1.1 示例节', 1],
                 [3, '1.1.1 示例小节', 2], [1, '第 2 章 示例', 2]])
    doc.save(out)
    doc.close()
    os.remove(tmp)
    return n


FILL_BADSHAPE = [{"find": "示例", "replace": "占位"}]   # 缺 para 键：apply_packs 曾在 int(pk["para"]) 抛裸 KeyError

# 第 10 份外部评测 F3 的三种带病形态（旧行为：未知 mode 静默降级 frag、
# frag 空 old 逐位插字仍报成功、para 非数值裸 traceback——全部现应判红退 1）
FILL_BADMODE = [{"para": 1, "mode": "replace", "old": "", "new": "示例新文本。"}]
FILL_EMPTYOLD = [{"para": 1, "mode": "frag", "old": "", "new": "示例新文本。"}]
FILL_BADPARA = [{"para": "内容提要", "mode": "full", "new": "示例新文本。"}]


def build_toc_samerun(x, out):
    r"""标题与 __PG__ 同 run 的目录段（第 10 份外部评测 F4 反形态样本）。

    翻过的车：toc_patch 从「不含 __PG__ 的首个 run」取标题，生产者没拆 run 时永远取不到，
    filled 0 missing 2 却照旧落盘退 0——成品带着 __PG__ 静默出厂。正确行为：全 miss 退 1、
    不写文件、提示查 run 拆分。"""
    doc = x.docx.Document()
    x.page_a4(doc)
    for t in ("第 1 章 示例", "第 2 章 示例"):
        p = doc.add_paragraph()
        r = p.add_run(t + "..........__PG__")   # 一整个 run：标题与占位拆不开
        r.font.size = x.Pt(12)
    doc.save(out)


TOC_SAMERUN_PAGES = [{"title": "第 1 章 示例", "level": 0, "page": 1},
                     {"title": "第 2 章 示例", "level": 0, "page": 2}]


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

    def styled(self, doc, text, style_name, size=None, ea="宋体"):
        r"""按内置样式排版（Heading 1 / Heading 2）：pPr 里只有 pStyle，body 不写 w:outlineLvl。"""
        p = doc.add_paragraph(text)
        try:
            p.style = doc.styles[style_name]
        except KeyError:
            pass        # 模板没这个样式就退回 Normal，形态由 verify() 的计数断言兜住
        for r in p.runs:
            if size:
                r.font.size = self.Pt(size)
            r._element.get_or_add_rPr().get_or_add_rFonts().set(self.qn("w:eastAsia"), ea)
        return p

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



# -------------------------------------- 样本六~十：2026-12-15 外部评测第四轮的反形态样本
# 四条 P1 有个共同结构：自带样本形态与判据假设同形，于是名册全绿而缺口长存。这几份专门反着造。

def build_heading_style(x, out):
    r"""标题全靠内置 Heading 样式、body 不写 w:outlineLvl。

    翻过的车（外部评测 P1-1 的掩护效应）：本技能判标题只认 w:outlineLvl，这类稿子
    heading.l1.count 报 0，而「标题缺 outlineLvl」不变式又恰好为 0——标题规格整段落空却全绿。
    正确行为：check 出「标题只带样式名」WARN，spec 给 heading.style_only 计数。"""
    doc = x.docx.Document()
    x.page_a4(doc)
    x.para(doc, PERSON + "示例稿（样式标题）", size=18, ea="黑体", center=True, bold=True)
    x.styled(doc, "示例概述", "Heading 1", size=16, ea="黑体")
    x.para(doc, "本段说明示例内容全部为合成假信息，正文按 " + ORG + " 口径撰写。", size=12, first_chars=200)
    x.styled(doc, "示例要点", "Heading 2", size=14, ea="黑体")
    x.para(doc, "要点正文同样为合成内容。", size=12, first_chars=200)
    x.styled(doc, "示例结论", "Heading 1", size=16, ea="黑体")
    x.para(doc, "结论正文同样为合成内容。", size=12, first_chars=200)
    doc.save(out)


def build_chapter_outline(x, out):
    r"""章式标题（第一章 / 第二章 / 第十章 / 第 3 章）写得像标题，却没带任何大纲级别。

    翻过的车（外部评测 P1-1）：is_heading 的「第N章」一支因正则多拼一个右方括号而永不匹配，
    于是 outline_missing 对章式标题恒为空，那条安全网永远 PASS。顺带旧字符集缺「十」，
    「第十章」也漏。正确行为：outline_missing 抓到这些段，check 判 FAIL 并退 1。

    四笔反形态（第五轮两笔 + 第六轮复测两笔）：
      ① 「第 3 章」——数字与「章」之间夹空格是排版变体，旧判据直接漏（N4 那节报告的口径边界）；
      ② 以章形态起头的代码行（带显式字号）不该被算成缺级标题——第五轮 N4 的误伤面；
      ③ R1：汉字≥6 的终端行（Consolas + 段底纹）——内容闸放行不成代码，旧口径会被误计缺级；
         修后必须走格式判据排除，outline_missing 仍是 4；
      ④ R2：靠样式继承字号的章形标题（run 不写 sz）——判红不覆盖它，必须落 outline_inherited 计数。"""
    doc = x.docx.Document()
    x.page_a4(doc)
    for t in ("第一章 示例总述", "第二章 示例方法", "第十章 示例结果", "第 3 章 示例附则"):
        x.para(doc, t, size=16, ea="黑体", bold=True)
        x.para(doc, "该章正文为合成假信息，仅用于验证判据形态。", size=12, first_chars=200)
    x.para(doc, "第一章 for i in range(n): x = f(i)", size=9, ea="宋体")
    # ③ R1 活样本形态：一句终端提示语，汉字远超 6 个、章形态起头，代码块格式（等宽+底纹）
    p3 = x.para(doc, "第一章 运行 python main.py 后窗口即关闭，详见输出末尾的退出码", size=9, ea="宋体")
    p3.runs[0].font.name = "Consolas"          # 顺带把 ascii/hAnsi 写成 Consolas
    rf = p3.runs[0]._element.get_or_add_rPr().find(x.qn("w:rFonts"))
    rf.set(x.qn("w:ascii"), "Consolas"); rf.set(x.qn("w:hAnsi"), "Consolas")
    ins(p3._p.get_or_add_pPr(), x.el("shd", val="clear", color="auto", fill="F2F2F2"), _ord())
    # ④ R2 活样本形态：章形标题但 run 不写显式字号（靠样式继承）
    p4 = doc.add_paragraph("第五章 样式继承字号的章题")
    p4.runs[0].font.bold = True
    p4.runs[0]._element.get_or_add_rPr().get_or_add_rFonts().set(x.qn("w:eastAsia"), "黑体")
    doc.save(out)

def build_order_violation(x, out):
    r"""pPr 子元素故意乱序：jc 排在 spacing 之前。

    用途（外部评测 P1-2）：normalize 经总入口必须能修——旧转发把不带 --fix 的调用一律按
    --check 送下去，带 --fix 又撞上不认这旗标的底层，于是「修」经入口不可达。"""
    doc = x.docx.Document()
    x.page_a4(doc)
    for txt in ("定序违规段：对齐写在行距之前。", "第二段同样乱序。"):
        p = doc.add_paragraph()
        pp = p._p.get_or_add_pPr()
        pp.append(x.el("jc", val="left"))          # 故意 append 而非 ins()：jc 应排在 spacing 之后
        pp.append(x.el("spacing", line=360, lineRule="auto"))
        p.add_run(txt)
    x.para(doc, "本段定序正常，用来确认判据不是见段就报。", size=12, first_chars=200)
    doc.save(out)


def build_fill_template(x, out):
    r"""中文占位符模板，外加一条带空格的畸形占位。

    翻过的车（外部评测 P2-2）：TOKEN 只认 ASCII，模板写中文花括号时改动数报 0、退码 0、
    产物里占位符原样留着——静默空转。正确行为：中文 token 正常替换；形态像 token 却没认下的
    必须打「未识别占位形态 N 处」。"""
    doc = x.docx.Document()
    x.page_a4(doc)
    x.para(doc, "填写：{{姓名}}　　编号：{{dept}}", size=12)
    x.para(doc, "单位：" + "{{单位}}", size=12)
    x.para(doc, "职务：{{ 职务 }}", size=12)      # 花括号内带空格，故意留一条未识别形态
    doc.save(out)


FILL_VALUES = {"姓名": PERSON, "单位": ORG, "dept": "示例部"}


def build_deck(path):
    r"""一页里塞两处真缺陷：文字量远超框高（溢出）+ 形状甩到画布外（越界）。

    用途（外部评测 P1-3）：pptx_measure.ps1 的 GHOST_CLEAN 诊断曾与 JSON 同行落 stdout，
    消费方整段 json.loads 抛 Extra data，两条版式断言整行消失只剩一句 WARN——真阳性被吞。"""
    pptx = _imp("pptx", "造溢出/越界幻灯片", required=False)
    if pptx is None:
        note("造 deck-overflow.pptx", "本机无 python-pptx，跳过（名册 pptx-com-rows 按缺样本 SKIP）")
        return None
    from pptx.util import Inches, Pt
    prs = pptx.Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[5])
    tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(2.2), Inches(0.22))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.text = "示例正文" * 90                      # 小框塞大段文字：BoundHeight 必然超框高
    for pgh in tf.paragraphs:
        for rr in pgh.runs:
            rr.font.size = Pt(14)
    s.shapes.add_textbox(Inches(8.6), Inches(0.4), Inches(3.0), Inches(0.6)).text_frame.text = "越界框"
    prs.save(path)
    return path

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
                     ("resume.pdf", build_resume), ("pdf-broken-xref.pdf", build_scan),
                     ("bookmarked.pdf", build_bookmarked)):
        p = os.path.join(out, name)
        fn(x, p)
        jobs.append((name, p))
    bp = os.path.join(out, "fill-badshape.json")
    open(bp, "w", encoding="utf-8").write(json.dumps(FILL_BADSHAPE, ensure_ascii=False) + chr(10))
    jobs.append(("fill-badshape.json", bp))
    # 第 10 份外部评测：fill 三种带病形态 + toc-patch 同 run 反形态（配套名册三新格）
    for nm, obj in (("fill-badmode.json", FILL_BADMODE), ("fill-emptyold.json", FILL_EMPTYOLD),
                    ("fill-badpara.json", FILL_BADPARA), ("toc-samerun-pages.json", TOC_SAMERUN_PAGES)):
        jp = os.path.join(out, nm)
        open(jp, "w", encoding="utf-8").write(json.dumps(obj, ensure_ascii=False) + chr(10))
        jobs.append((nm, jp))
    sp = os.path.join(out, "toc-samerun.docx")
    build_toc_samerun(x, sp)
    jobs.append(("toc-samerun.docx", sp))
    # 第四轮外部评测（P1-1/P1-2/P2-2/P1-3）的反形态样本：判据以前看不见的那些形态
    for name, fn in (("heading-style.docx", build_heading_style),
                     ("chapter-outline.docx", build_chapter_outline),
                     ("order-violation.docx", build_order_violation),
                     ("fill-cjk.docx", build_fill_template)):
        p = os.path.join(out, name)
        fn(x, p)
        jobs.append((name, p))
    vp = os.path.join(out, "fill-cjk-values.json")
    open(vp, "w", encoding="utf-8").write(json.dumps(FILL_VALUES, ensure_ascii=False, indent=1) + chr(10))
    jobs.append(("fill-cjk-values.json", vp))
    dp = build_deck(os.path.join(out, "deck-overflow.pptx"))
    if dp:
        jobs.append(("deck-overflow.pptx", dp))

    xp = build_formulas(out, os.path.join(out, "sample-formulas.xlsx"))
    if xp:
        jobs.append(("sample-formulas.xlsx", xp))
    return pymupdf, x, jobs


def verify(out, pymupdf, pypdf):
    docx = _imp("docx", "回读 docx 形态")
    files = ["form-baseline.docx", "sample-report.docx", "resume.pdf", "pdf-broken-xref.pdf",
             "heading-style.docx", "chapter-outline.docx", "order-violation.docx",
             "fill-cjk.docx", "fill-cjk-values.json",
             "bookmarked.pdf", "fill-badshape.json",
             "fill-badmode.json", "fill-emptyold.json", "fill-badpara.json",
             "toc-samerun.docx", "toc-samerun-pages.json"]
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
    say("主样本齐活", present == len(files), "在场 %d/%d 合计 %.1f KB" % (present, len(files), total / 1024.0))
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

    # 新样本必须真带那个「会翻车的形态」——形态不在，名册格就是假绿
    try:
        import collect_spec
    except Exception as ie:
        say("反形态样本可回读", False, "import collect_spec 失败: %s" % ie)
        collect_spec = None
    if collect_spec:
        for nm, fn_chk, desc in (
            ("heading-style.docx",
             lambda s: s["heading"]["l1"]["count"] == 0 and s["heading"]["style_only"] >= 3 and not s["outline_missing"],
             "l1 落空且 style_only 在场且章判据不误伤"),
            ("chapter-outline.docx",
             lambda s: len(s["outline_missing"]) == 4 and not s["heading"]["style_only"]
             and not any("range" in str(v) for v in s["samples"]["outline_missing"])
             and not any("窗口即关闭" in str(v) for v in s["samples"]["outline_missing"])
             and len(s.get("outline_inherited") or []) == 1,
             "章式标题（含夹空格变体）恰好 4 段进 outline_missing；多汉字代码行走格式判据排除（R1）；样式继承字号章题落 outline_inherited=1（R2）"),
            ("order-violation.docx",
             lambda s: len(s["ppr_order_bad"]) >= 2,
             "pPr 定序违规段在场"),
        ):
            fp = os.path.join(out, nm)
            if not os.path.exists(fp):
                say("样本形态 " + nm, False, "缺文件")
                continue
            try:
                sp = collect_spec.spec_of(fp)
                say("样本形态 " + nm + " " + desc, fn_chk(sp),
                    "l1=%s style_only=%s outline_missing=%s inherited=%s 乱序=%s" % (
                    sp["heading"]["l1"]["count"], sp["heading"]["style_only"],
                    len(sp["outline_missing"]), len(sp.get("outline_inherited") or []),
                    len(sp["ppr_order_bad"])))
            except Exception as se:
                say("样本形态 " + nm, False, "回读异常 %s" % se)
        fc = os.path.join(out, "fill-cjk.docx")
        if os.path.exists(fc):
            try:
                zf = zipfile.ZipFile(fc)
                raw = zf.read("word/document.xml").decode("utf-8", "ignore")
                zf.close()
                say("样本形态 fill-cjk.docx 三种占位齐",
                    "{{姓名}}" in raw and "{{dept}}" in raw and "{{ 职务 }}" in raw,
                    "中文=%s ASCII=%s 带空格=%s" % ("{{姓名}}" in raw, "{{dept}}" in raw, "{{ 职务 }}" in raw))
            except Exception as fe:
                say("样本形态 fill-cjk.docx", False, "回读异常 %s" % fe)
        # toc-samerun 形态回扫：翻车形态＝标题与 __PG__ 同一个 w:t 文本节点，拆不成两半；
        # 形态不在则名册 toc-patch-missing 格是假绿。
        sc = os.path.join(out, "toc-samerun.docx")
        if os.path.exists(sc):
            try:
                z3 = zipfile.ZipFile(sc)
                raw3 = z3.read("word/document.xml").decode("utf-8", "ignore")
                z3.close()
                same = (">第 1 章 示例..........__PG__<" in raw3) and (">第 2 章 示例..........__PG__<" in raw3)
                say("样本形态 toc-samerun.docx 标题与 __PG__ 同节点", same,
                    "两段各一个 w:t" if same else "被拆成多节点，反形态不成立")
            except Exception as ce:
                say("样本形态 toc-samerun.docx", False, "回读异常 %s" % ce)

        for nm in ("heading-style.docx", "chapter-outline.docx", "order-violation.docx",
                   "fill-cjk.docx", "toc-samerun.docx", "deck-overflow.pptx"):
            fp2 = os.path.join(out, nm)
            if not os.path.exists(fp2):
                continue
            try:
                z2 = zipfile.ZipFile(fp2)
                t2 = " ".join(z2.read(n).decode("utf-8", "ignore") for n in z2.namelist() if n.endswith(".xml"))
                z2.close()
                hits = [w for w in BANNED if w in t2]
                say("%s 无原项目词" % nm, not hits, "命中=%s" % hits if hits else "回扫干净")
            except Exception as be:
                say("%s 无原项目词" % nm, False, "回读异常 %s" % be)

        dk = os.path.join(out, "deck-overflow.pptx")
        if os.path.exists(dk):
            try:
                import pptx as _pp
                pr = _pp.Presentation(dk)
                say("样本形态 deck-overflow.pptx 两缺陷形状在场",
                    len(pr.slides) == 1 and len(pr.slides[0].shapes) >= 3,
                    "页数=%s 形状=%s" % (len(pr.slides), len(pr.slides[0].shapes)))
            except Exception as pe:
                say("样本形态 deck-overflow.pptx", False, "回读异常 %s" % pe)
        else:
            note("deck-overflow.pptx", "不在场（本机无 python-pptx）；名册 pptx-com-rows 按缺样本 SKIP")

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

    for f in ("resume.pdf", "pdf-broken-xref.pdf", "bookmarked.pdf"):
        p = os.path.join(out, f)
        if not os.path.exists(p):
            continue
        d = pymupdf.open(p)
        txt = " ".join((d[i].get_text() or "") for i in range(d.page_count))
        d.close()
        hits = [w for w in BANNED + ("@", "1380000", "1390000") if w in txt]
        say("%s 文本层无原项目词与联系方式" % f, not hits, "命中=%s" % hits if hits else "回扫干净")

    # 第八份外部评测 P1-1/P2-2：样本要真喂到被测脚本身上——形态断言全过但脚本吃不下，等于没样本。
    # 这里跑的是与名册格同一批行为断言的最小版（名册格在 regress 里，两者互为哨兵）。
    import subprocess, tempfile
    _toc = os.path.join(SCRIPTS, "toc_from_pdf.py")
    if os.path.exists(os.path.join(out, "bookmarked.pdf")):
        _j = os.path.join(tempfile.gettempdir(), "mkf_toc.json")
        r1 = subprocess.run([sys.executable, "-X", "utf8", _toc, os.path.join(out, "bookmarked.pdf"), _j],
                            capture_output=True, timeout=60)
        _o = (r1.stdout or b"").decode("utf-8", "replace")
        _map = False
        try:
            _rows = json.load(open(_j, encoding="utf-8"))
            _map = bool(_rows) and all(r.get("page") for r in _rows)
        except Exception:
            pass
        say("toc-from-pdf 吃下 bookmarked.pdf（退0且页码全映射）", r1.returncode == 0 and _map,
            "rc=%s 尾行=%s" % (r1.returncode, _o.strip().splitlines()[-1][:60] if _o.strip() else "空"))
    if os.path.exists(os.path.join(out, "resume.pdf")):
        r2 = subprocess.run([sys.executable, "-X", "utf8", _toc, os.path.join(out, "resume.pdf"),
                             os.path.join(tempfile.gettempdir(), "mkf_toc2.json")],
                            capture_output=True, timeout=60)
        _o2 = (r2.stdout or b"").decode("utf-8", "replace") + (r2.stderr or b"").decode("utf-8", "replace")
        say("toc-from-pdf 对无书签 PDF 退3 打 NO_OUTLINE 不裸崩", r2.returncode == 3 and "NO_OUTLINE" in _o2 and "Traceback" not in _o2,
            "rc=%s" % r2.returncode)
    _fill = os.path.join(SCRIPTS, "fill_docx.py")
    if os.path.exists(os.path.join(out, "fill-badshape.json")):
        r3 = subprocess.run([sys.executable, "-X", "utf8", _fill, os.path.join(out, "sample-report.docx"),
                             os.path.join(out, "fill-cjk-values.json"),
                             os.path.join(tempfile.gettempdir(), "mkf_fill.docx"), "--packs"],
                            capture_output=True, timeout=60)
        _o3 = (r3.stdout or b"").decode("utf-8", "replace") + (r3.stderr or b"").decode("utf-8", "replace")
        say("fill --packs 喂 token 表退2 打形态不符（假绿已堵）", r3.returncode == 2 and "形态不符" in _o3 and "OK ->" not in _o3,
            "rc=%s" % r3.returncode)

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
        # 与 docwk._cap 的能力表对齐（0.1.13 加 WPS 侧六名时这里没跟——本轮 make_fixtures --check 才暴露）
        known = {"word", "word_com", "office_com", "kit", "soffice", "pymupdf", "pdf2docx", "pypdf", "rapidocr",
                 "python_docx", "openpyxl", "python_pptx", "pptx", "excel", "excel_com", "powerpnt", "ppt_com",
                 "venv", "py_alt",
                 "kwps", "wps_word", "ket", "wps_excel", "kwpp", "wps_ppt", "wpscli", "wps",
                 "ms_word", "ms_excel", "ms_ppt"}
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
