# 格式附件 · PDF（读原件／只出不改／保格式改内容）

## 定位
PDF 是**产出物与读取源**，不是可编辑模板——通用实现（pypdf/pdfplumber/reportlab + LibreOffice）也只提供抽取、合并、拆分、旋转、表单填充，没有"照版式改内容"。三条路按需求分流：
- **读原件**（文本/资产/结构）→「定标 · 三件套」；
- **只出不改**（Office→PDF 交付）→「执行 C」；
- **保格式改内容**（模板类：单页信息表、海报、表单）→「执行 B 六步」，**回源文件重建，禁止直接动 PDF**（覆盖文本层重排=伪命题，不做）。
对象级操作（合并/拆分/旋转）装 pypdf 后可做，见「执行 A」；扫描件文本级抽取走 `python scripts/docwk.py ocr 扫描件.pdf -o <任务目录>`（离线 OCR，判据守在名册 `ocr-golden` 格）。**扫描件只承诺文本级 OCR**：出来的是检出序的行文本，行序≠版面序；**版面重建、手写、印章一律超范围**——开工前报用户并给替代，别默默试错。
**库从哪来**：pymupdf 属核心档（v0.1.4 起，`requirements.txt`）；其余 PDF 扩展库（pypdf / pdfplumber / reportlab / docxtpl / pdf2docx）在 `requirements-pdf.txt` 按需档。三条自备路：`python scripts/docwk.py setup`（一键，先探现成库、镜像阿里→清华→PyPI 回退），`python -m pip install pypdf pdfplumber reportlab pdf2docx`，或把已含这些库的目录指到 `DOC_WORK_LIBS`（可多个，按系统路径分隔符拆）。缺库时 `docwk.py pdf`／`ocr`／`pdf2docx` **退 3 并打印装法**——那是缺依赖，不是脚本坏了。探针：`python -c "import pypdf, pymupdf; print('ok')"`，或直接看 `docwk.py doctor` 的 `PDFLIBS` 行。

## 定标 · 读原件三件套（先量再定路线）
1. **渲原页图**：`python scripts/docwk.py pdf-render 原件.pdf --out <新建目录> [--pages 1,2] [--dpi 150]`（PDF 输入不走 `docwk.py render`——那是 docx 的通道）。它用 PyMuPDF 光栅化并断言图数＝页数（少一张退 3，不会「渲染成功但没图」）；有 Kit 时也可 `"<node>" "<cli.js>" render --input 原件.pdf --output-dir <新目录> [--pages 1] [--dpi 300]`（`DOC_WORK_KIT_CLI` / `DOC_WORK_NODE`）。`python scripts/docwk.py doctor` 的 `KIT` / `SOFFICE` / `PDFLIBS` 三行当场告诉你走哪条。模板类 PDF **必须先看图再动手**——文本层不含任何版式信息（配色/栏宽/照片位置都只在图里）。
2. **抽文本层**：pypdf `page.extract_text()`（PyMuPDF 的 import 名用 `pymupdf`，`fitz` 是弃用别名）。现成入口 `python scripts/docwk.py pdf 原件.pdf -o <新目录>`（= `scripts/pdf_probe.py`）：页数 / 逐页文本 / 内嵌图三项一次打完并落 report.json（页图仍按第 1 步单独渲）；坏 xref／非标导出件 pypdf 抛异常时自动降级 pymupdf 重跑并打 `ENGINE=fitz(fallback)`（库目录可用 `--libs` 覆盖，默认读 `DOC_WORK_LIBS`）。
3. **抽内嵌资产**：pypdf `page.images` 落盘（历史实测：从某示例单页文档抽出头像图、回插新版原位；尺寸随件而定）。照片、徽标、logo 都走这条路，别让用户重发。
- 过关判据：页数、逐页去空白字符数、图片数、元数据四项有数；与渲图抽查一致（防「读得到但不全」）。

## 执行
### A · 读取与对象操作（pypdf；下列断言都在样本上跑过，你机器上照同样断言复现）
- 文本/元数据：`PdfReader` + `extract_text()`（断言按"去空白后包含"比较，见独有毒点）/ `reader.metadata`。
- 内嵌图：`page.images` 逐个落盘（含扩展名按 `im.name` 取）。
- 合并：`PdfWriter().add_page` 逐页追加（断言 1+1=2 页）；拆分：每页单写一个文件（断言抽出页数对得上）；旋转：`page.rotate(90)`，核验回读 `page['/Rotate']`（断言 =90）。
- **仍做不到**：表单填充、加密/解密、加水印（merge_page 路线未验证，别承诺）。报用户并给替代方案。OCR 已不属于此列（见「定位」节）。

### B · 保格式改内容（模板类主路径，六步；某示例单页文档改版跑通）
0. **备份原件**（写进你自己的 `<备份目录>`），原 PDF 此后只作真值与对照。
1. 读原件三件套：渲原页图 + 抽文本 + 抽内嵌资产；版式规格（色值、栏宽、表格结构、照片位置与尺寸、分区线样式）逐项从**图**上量，文本层只用来核对内容。
2. 照图重建源 docx（忠实模板：模板没有的不自加）；**内容变更只写进生成器头部的内容源**，版式参数与内容分离。
3. `python scripts/ooxml_normalize.py 工作.docx --check` 必须 0（手写 pPr/tcPr 必踩定序；表格定宽三条见 `pitfalls.md` §3，跑 `python scripts/verify_format.py` 验「表格溢出版心 张=0」）。
4. Word 类 COM（Word.Application 或 KWPS.Application，调用签名实测一致）一次性内联 `ExportAsFixedFormat(out, 17)` + `ComputeStatistics(2)` 页数断言；两侧都没有才 `soffice --headless --convert-to pdf`（或 `docwk.py render`）导出，页数用 `python -c "import pymupdf; print(len(pymupdf.open('out.pdf')))"` 实测，并在交付说明写清通道；页数超预期进「单页适配循环」。
5. 渲图对照：`pwsh -File scripts/word_pagepng.ps1 -Path 成品.docx -Pages 1 -OutDir <新建目录>`（无 Word 时 `python scripts/docwk.py render 成品.docx --out <新建目录> --pages 1`）渲新版，与原渲图逐项比：照片在不在、信息条/表格有没有溢出右缘、分区线与字号观感。
6. 交付：格式与原件一致（PDF）；覆盖还是新名听用户；备份链完整可回退。
- **单页适配循环**：页数 > 预期 → 按档压缩（字号 → 行距 → 段前后距 → 页边距 → 精简措辞），每档重建后重跑第 4 步断言；**最多 3 轮**，不收敛就报版式瓶颈，别无限调参（示例：某件两轮从 2 页收到 1 页；轮数与页数按你的件实测）。
- 替代路线（快但版式≠原件）：Word COM `Documents.Open(pdf)` → `SaveAs2(out, 16)` 重排成 docx 再逐段替换（示例：某两页件约 1 分钟量级，表格保住、图表变位图；耗时按你机器实测为准）。只在用户接受「内容对、版式近似」时用。
- **pdf2docx（首选快路）**：`python scripts/docwk.py pdf2docx 原件.pdf 工作.docx`（等价 `from pdf2docx import Converter; cv.convert(out)`）——单页模板件秒级转出可编辑 docx，照片/信息条/分区线/配色基本原样复刻（具体耗时按你机器实测为准）。转后**必渲图对照**再逐段替换：常见小瑕疵是杂散符号（段末多出的"•"）与段落合并（末两条要点并成一行），逐段替换前先按 `fill_docx` 的合并 run 口径检查目标段是否完整。版式复杂或转换散架时，回落到上面的"照原图重建"六步。库来源见「定位」末行（`pip install` 或 `DOC_WORK_LIBS`，缺库退 3）。

### C · 只出不改（Office → PDF）
- 要「跟 Word 一模一样的版式」：Word 类 COM `ExportAsFixedFormat($pdf, 17)`（仅 Windows + 桌面版 Word 或 WPS 文字；体积随件而定，别拿别人的数字当判据）。收方用哪套打开，就用哪套出图——`CHANNEL=wps` 与 `CHANNEL=word` 都算真值通道，`kit` / `lo` 是估算。
- 通用/批量：Kit `convert --input … --output out.pdf`（docx/xlsx/pptx→pdf 都支持），或 `soffice --headless --convert-to pdf --outdir <目录> …`。`python scripts/docwk.py render` 已把这两级封装好并打印 `CHANNEL=`。

### D · 读结构与书签
- `python scripts/docwk.py toc-from-pdf 成品.pdf pages.json`（= `scripts/toc_from_pdf.py`）：解 `/Outlines`、按 `/Type/Pages` 的 `/Kids` 排页序（没装 pypdf 时的兜底路子；装了 pypdf 也可直接 `reader.outline`，二选一，别混用口径）。

## 收口断言层
页数、书签树（逐条打印）、**内嵌图数量与原件对账**、逐页渲图抽看关键词可读、字体清单（源 OOXML/docProps + 渲染通道回的 `missingFonts`；中文是否真嵌入看导出后渲图字形）。
模板类交付五件套，全部打印成数字：**页数=预期 / 关键词清单全命中（去空白比较）/ 禁用词残留=0 / 图片数=原件数 / 终检渲图已读**。

## 独有毒点
- **Word 类 COM 只有 Windows + 桌面版 Word 或 WPS 才有**：探针 `python scripts/docwk.py doctor` 打 `WORD_COM` 与 `OFFICE`（两侧分别列）。不可用（非 Windows，或受限沙箱报 `80080005`）时导出降级 `soffice --headless --convert-to pdf`／Kit `convert`、判版式降级 Kit `render`，并在交付说明照 `CHANNEL=` 写明通道。
- pdftotext 类工具换行会拆词，文本断言按"去空白后包含"比较，别按行比对。
- **`scripts/word_pagepng.ps1` 的退出码本身就是判据**：`-OutDir` 绝对/相对都认，页号支持 `1-3` 区间（Kit 只认逗号列表，脚本内部展开），且**图数不足退出码 3、COM 不可用退出码 4**——不会有「PNG=0 却退出 0」。见到 3 去查渲染通道的 `--output-dir` 与页号；见到 4 就是没有 Word，改走 `python scripts/docwk.py render`。
- **文本抽取 ≠ 版式**：extract_text 丢栏结构、丢配色、丢图片位置；据此"重写"等于毁模板（历史翻车：v1 直接重排，用户原版式与照片全丢，返工两轮）。模板类必须先走「执行 B」第 1 步。
- pypdf 抽中文文本正常，但**别拿它做版式判断**；渲图才是版式真值（与 pitfalls §15-3「LO 渲染≠Word」同理）。
- **扫描件判型不靠猜**：`python scripts/docwk.py quick 原件.pdf` 退 5 就是扫描件（底层判据＝逐页去空白字符数接近 0）；改走 `docwk.py ocr`，且只承诺文本级（见「定位」）。