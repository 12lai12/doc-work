# 办公文档作业 · 代码小抄（按需取用）

服务于：备料与执行段。按格式查代码的库，不按流程排；填 token 的成品脚本在 `scripts/`，核验判据在 `verify.md`（收口段）。

配合 `doc-work` 技能用。原则都一样：**在副本上操作、保留模板格式只换文字、值放 JSON**。填 token 的成品脚本见 `scripts/fill_docx.py`（merge + fill + 校验）。

## A. Word（python-docx）

### A1. 设中文字体（eastAsia 必须单设）
```python
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def run_font(r, cn, en, size, bold=False):
    r.font.size = Pt(size); r.font.bold = bold; r.font.name = en or cn
    rpr = r._element.get_or_add_rPr(); rf = rpr.find(qn("w:rFonts"))
    if rf is None: rf = OxmlElement("w:rFonts"); rpr.insert(0, rf)
    rf.set(qn("w:eastAsia"), cn)   # 中文字体走 eastAsia
```

### A2. 填字段：保留模板那段 run 的格式，只换文字（别新建裸段落顶掉版式）
```python
def fill_run_text(paragraph, new_text):
    # 取第一个 run 改文字，其余 run 清空——沿用原 run 的字体/字号/下划线
    if not paragraph.runs:
        paragraph.add_run(new_text); return
    paragraph.runs[0].text = new_text
    for r in paragraph.runs[1:]:
        r.text = ""

# 封面"姓 名：____"这种：定位到该段，替换下划线占位或直接填 run[0]
```

### A3. 扫描文本框 / 隐藏容器里的字（d.paragraphs 抓不到）
```python
def frame_text(d):
    for tb in d.element.body.iter():
        if tb.tag.endswith("}txbxContent"):
            yield "".join(t.text or "" for t in tb.iter(qn("w:t")))
```

### A4. 删引导文本框 / 封面残留箭头（v:line/v:shape 无文字箭头）

**先 dry-run**：`keys` 里有单字「号」「说明」，命中面很宽。调用前先把每个命中文本框的完整文字与数量打印出来，确认后才真删；只允许在副本上删；删后重新核验节数与页数。
```python
for tb in [e for e in d.element.body.iter() if e.tag.endswith('}txbxContent')]:
    s = ''.join(t.text or '' for t in tb.iter(qn('w:t')))
    if any(k in s for k in keys): print('将删文本框:', repr(s[:80]))   # 先列再删
```
```python
_HOST = ("}drawing", "}pict", "}object", "}anchor", "}inline", "}AlternateContent")
def _host(el):
    a = el
    while a is not None:
        if any(a.tag.endswith(x) for x in _HOST): return a
        a = a.getparent()

def drop_guide_boxes(d, keys=("黑体","宋体","仿宋","号","段前","居中","装订","页码","说明")):
    for tb in [e for e in d.element.body.iter() if e.tag.endswith("}txbxContent")]:
        s = "".join(t.text or "" for t in tb.iter(qn("w:t")))
        if any(k in s for k in keys):
            h = _host(tb)
            if h is not None and h.getparent() is not None: h.getparent().remove(h)

def drop_cover_arrows(d, n=16):   # 封面常在前若干段
    for p in d.paragraphs[:n]:
        for r in list(p._p.findall(qn("w:r"))):
            if any(x.tag.endswith("}pict") for x in r): p._p.remove(r)
```

### A5. 静态目录的点前导（别硬打省略号/空格）
```python
from docx.enum.text import WD_TAB_ALIGNMENT as TA, WD_TAB_LEADER as TL
def toc_line(p, title, page, width_pt):
    p.paragraph_format.tab_stops.add_tab_stop(Pt(width_pt), TA.RIGHT, TL.DOTS)
    p.add_run(title); p.add_run("\t" + str(page))   # \t = 制表符
```

### A6. 填模板标准动作：合并被拆散的 run、按 token 填、断言无残留

完整实现见 `scripts/fill_docx.py`（含 `--dry-run` 与 `--packs` 变更包模式，同一份代码不再抄第二遍）。为什么要先合并 run 见 `pitfalls.md` §0；残留断言扫全文档 `w:t`（含文本框、脚注、尾注、批注），不是只扫 `d.paragraphs`。

### A7. 表格里"重复行"（一页 N 条记录 / mail-merge 类）
```python
# 模板表：表头 + 一行带 {{fld}} 占位的数据行；按数据条数复制该行。
def repeat_data_row(table, data_row_idx, records):
    import copy
    tr = table.rows[data_row_idx]._tr
    for _ in records[1:]:
        table._tbl.append(copy.deepcopy(tr))      # 追加同款空模板行
    for ri, rec in enumerate(records):
        row = table.rows[data_row_idx + ri]
        for cell, val in zip(row.cells, rec):    # 逐格写值，沿用首 run 格式
            p = cell.paragraphs[0]
            if p.runs:
                p.runs[0].text = str(val)
                for r in p.runs[1:]: r.text = ""
            else:
                p.add_run(str(val))
```

## B. Excel（openpyxl）

- 残留判据与 Word 同：判「干净」的标准是残留计数 0，不是看起来没字。合并单元格只能写左上角，其余是 MergedCell，写它会报错。
```python
from openpyxl import load_workbook
# 复制原件 → 开副本；keep_vba=True 保宏；data_only=False 保公式（别把公式读成值再写回）
wb = load_workbook("template_fill.xlsx", keep_vba=True)
ws = wb["Sheet1"]
# 合并单元格：只能写左上角，其余是 MergedCell（写它会报错）
ws["B2"] = "填进去的值"            # 直接按坐标
# 想保格式就只改 .value，别重建单元格；样式在 cell.font/fill/border 上
# 表头/标题行带样式：往里塞数据时从数据首行起，别覆盖表头那几行
wb.save("out_fill.xlsx")          # 新文件名，别覆盖模板
```

## C. PPT（python-pptx）

- 残留判据同：母版与版式提示文字、批注都不在 slide 文本里，核验要专门过一遍；判干净 = 残留计数 0。
```python
from pptx import Presentation
prs = Presentation("template.pptx")
slide = prs.slides[0]
# 按占位符填，别手画版式：placeholder 有 idx（对应母版版式）
for ph in slide.placeholders:
    if ph.placeholder_format.idx == 0:      # 通常是标题
        ph.text = "标题文本"
    elif ph.placeholder_format.idx == 1:     # 内容
        tf = ph.text_frame; tf.text = "第一行"
        for line in ["第二行", "第三行"]:
            tf.add_paragraph().text = line
# 换图：先删原图再 add_picture 同位置；图片/字体可用性仍受渲染端影响
prs.save("out.pptx")
```

## D. Word 类 COM（PowerShell）：互转 / 读真实页码 / 刷新目录

> 下面 `Word.Application` 在只装 WPS 的机器上换成 `KWPS.Application` 即可，其余调用签名实测一致
> （四参 `Documents.Open`、六参 `ExportAsFixedFormat`、`ComputeStatistics`、`Range.Information`）。
> 不想手挑就把这段交给 `scripts/docwk.py`（`render` / `word-measure` 走 `office_suite.ps1` 自动判族）。
> 演示组件不同：`KWPP.Application` 写 `Visible` 会抛 HRESULT，见 `references/formats/pptx.md`。

> **Word COM 可用性要先探一次再下结论**：探针 `python scripts/docwk.py doctor`——它打 `WORD_COM / KIT / SOFFICE / PDFLIBS / 建议通道`，当场说明这轮走哪级通道（示例值按你机器实测为准）。Word 可用时 Open / Repaginate / ComputeStatistics / Information(3) / ExportAsFixedFormat / SaveAs2 都正常，目录页码就靠它测。**若**报 `80080005 CO_E_SERVER_EXEC_FAILURE` 或 `0x800A13E9`，只有两种成因：本机没有桌面版 Word（非 Windows 一律如此），或 Windows 沙箱禁了命名管道与跨进程 RPC（受限模式）——**重试无用**，直接降到 Kit／系统 LibreOffice 通道，并在交付说明写清版式以降级通道为准。下面配方只在装有桌面版 Word 的 Windows 上有效。
> 替代路径（仅 Word 不可用时）：LibreOffice 转 PDF 后读 PDF 的 `/Outlines` 书签表拿「标题到真实页码」，不需要截图（判据见 `verify.md` 收口段）——`python scripts/docwk.py toc-from-pdf 成品.pdf pages.json`。
```powershell
# 先清残留 Word，再转格式 / 读页码
Get-Process WINWORD -EA SilentlyContinue | Stop-Process -Force; Start-Sleep -m 300
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
try {
  $d = $w.Documents.Open($src, $false, $false)            # $src=副本，不动原件
  $pg = $null
  foreach ($p in $d.Paragraphs) { if ($p.Range.Text.Trim() -eq "第一章  绪论") { $pg = $p.Range.Information(3) } }  # 3 = wdActiveEndPageNumber（物理页）；1 = wdActiveEndAdjustedPageNumber（有分节重编号时的显示页）
  $d.TablesOfContents.Item(1).Update()                    # 刷新真实目录（静态目录两遍法用得上）
  $d.Save()                                              # 会重排结构：存完重新核验节数/页码
  $d.SaveAs2($dst, 0)                                    # 0 = doc ; 16 = docx
  $d.Close($false)
} finally { $w.Quit() }                                   # 只 Close 不退 = 留进程锁文件
```

## E. 渲染核验（走统一入口，别自己拼通道）
- 三级通道，按序降级：**① Office COM（Windows）→ ② LibreOffice Kit（`DOC_WORK_KIT_CLI` 指它的 cli.js，node 用 `DOC_WORK_NODE`；DSH 宿主里这两个路径由官方 office 技能注入，可整个跳过）→ ③ 系统 LibreOffice（`DOC_WORK_SOFFICE`，`soffice --headless --convert-to pdf` 再 PyMuPDF 光栅化，打印 `CHANNEL=lo`）**。入口只有一个：`python scripts/docwk.py render IN.docx --out <新建目录> --pages 1,2`，它自己选通道并打印 `CHANNEL=word|kit|lo|none`，出 PNG 后再读图。
- 两个参数坑：`--pages` 只认逗号列表（`1-3` 区间 Kit 那一级不认，脚本内部展开）；`--out` 传**尚不存在**的新目录（已存在会 `EEXIST`）。
- 渲染配额见 SKILL.md 格式路由表：默认 0 页；每个版式风险点最多 1-2 页；同一改动不重复渲；一次出齐相关页再读图。

## F. 封面"填空下划线"（姓名/学院/日期…要等长、且 Word 打开也对齐）
**别用带下划线的空格凑长度**——空格/数字/汉字宽度随字体变，LibreOffice 预览等长、Word 一开就长短不一。改用制表位下划线前导：
```python
from docx.shared import Pt
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
# 段落：左边距对齐到表格可见左边缘 = tblInd（不是 tblInd+单元格边距），且 firstLine=0
ind.set(qn('w:left'), str(TBLIND)); ind.set(qn('w:firstLine'), '0')
# 只设两个 tab：居中(放值) + 收尾(线右端)，前导都=下划线
# 千万别设三个 tab：多出的"起始 tab"会在冒号后留一截短线
ts = p.paragraph_format.tab_stops
ts.add_tab_stop(Pt(CENTER/20), WD_TAB_ALIGNMENT.CENTER, WD_TAB_LEADER.LINES)
ts.add_tab_stop(Pt(END/20),    WD_TAB_ALIGNMENT.LEFT,   WD_TAB_LEADER.LINES)
# 标签不带下划线；值那一段必须自带单下划线(w:u single)，否则线在值处断开
# 文本结构：标签：\t值\t
```
- 值居中、线连续穿过值；多行共用同一对 CENTER/END 坐标 → 等长且右端对齐。
- **什么时候改用单元格下框线**：要求"每条线等长且与文字长短无关"、或值要折行（长标题放不下）时，制表位线会跟着文字走；此时用表格值列 `tcBorders/bottom`（做法与坑见 pitfalls §15 第 5 条）。两种方案二选一都能打印出线；**空格下划线是唯一禁止的**（Word 打印时被裁，见 pitfalls §15 第 4 条）。
- 数值（TBLIND/CENTER/END）现场读模板真值，别写死。
- 改完按收口段核验：版式类用 `python scripts/docwk.py render` 转 PDF 渲相关页看图，声明类读 OOXML 断言（字号、行距、缩进、域位置、引用完整性、残留计数 0）。声明类以 XML 断言为准，版面类以 Word 实测/渲图为准；Word 不可用（非 Windows 或受限沙箱）才整轮走 Kit／系统 LibreOffice，并在交付说明写清用的是哪级通道（照 `render` 打印的 `CHANNEL=` 写）；像素级差异不追，如实写进交付说明。
