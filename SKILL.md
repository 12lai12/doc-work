---
name: doc-work
description: 任务涉及 Word/PPT/Excel/PDF 文件（.docx/.pptx/.xlsx/.pdf 等格式）即使用，包括制作、修改、排版、批量处理、转换、核验交付件，以及阅读、提取、比对其中内容；用户以文档、论文、说明书、幻灯片、表格等词指称对象而未提格式名时，同样触发；未明说格式或技能名亦应使用。边界：非办公文档载体（纯网页、代码、数据库）不适用本技能。
---

# 办公文档作业

## 0. 边界：先判要不要走完本技能

| 情况 | 怎么办 |
|---|---|
| **只读内容**（看/抽/比对，净零写入） | 只做抽取：python-docx、pdf_probe.py（PDF）、openpyxl/python-pptx；**「只是看内容」就别加载其余部分**。很多机器**没有 pandoc**，别默认它存在、别写 pandoc 命令；抽文本用 python-docx / pdf_probe.py / openpyxl |
| 网页、代码、数据库 | 不适用本技能 |
| 扫描件／超范围 | 扫描件**不再超范围**：文本级走 `docwk.py ocr`（rapidocr 离线可用，量级参考约 10s/页，示例值按你的机器实测为准；中文打印体可对账）；**仍超范围**：PDF 表单填充、加密 PDF、罕见转换、版面重建/手写/印章——开工前报用户＋给替代，不试错。判型由 `docwk.py quick` 退 5 给出，**不许靠猜** |

**两档姿态（默认轻档）**：纯转换／纯抽取／看一眼／一次性不过审的交付 → `docwk.py quick IN.pdf OUT.docx`（或 `quick IN.docx` 探型）一次打完、3 行收口，**不读 formats、不走下面四段三相、不写档案**——quick 内部已固化：判型→转换→定序自修→抽验，失败给出路而非 traceback。命中任一条转重档走全流程：①套模板/规定格式 ②页码目录要回填 ③交付要过审或多版留痕 ④多节排版 ⑤用户点名版式质量。

## 1. 开工 30 秒：资源路由（强制）

**前置检查（第一次用先跑）**：`python scripts/docwk.py doctor` —— 打印本机可用通道（`TREE`/`STAMP`/`MANIFEST` 自证入口身份 · `SHELL`（本轮起的壳与无旁路执行策略）· `WORD_COM` / `EXCEL_COM` / `PPT_COM` / `OFFICE`（微软侧与 WPS 侧逐 ProgID 真起一次）/ `WPSCLI` / `KIT` / `SOFFICE` / `PYLIBS`（逐库实测 docx/pptx/openpyxl/pypdf/pymupdf 在不在，缺哪库直接点名并给连带后果）/ `PDFLIBS` / 建议通道），据此决定这轮走哪套 Office COM（微软或 WPS）还是降级通道，不必再猜环境；`PDFLIBS=none` 时 `docwk.py setup` 一键补齐（解释器优先用宿主捆绑——除 pymupdf 外核心库皆自带）。 **Office COM 一侧是双套件**：本机装了 Microsoft Office 或 WPS 任一就算有 COM 通道，纯 WPS 机器**不许判成「没装 Office、只能降级」**（两侧不等价：ProgID／进程名／静默方式／僵尸判据四处差异，判族只认 CLSID 全长）；命中的哪侧由 `CHANNEL=word`／`CHANNEL=wps` 报出，`wps` 也是真值通道之一、但按 WPS 口径，交付说明要写明「页码/版式取自 WPS，与 Word 可能有分页差」——细则见 references/environment.md「Office COM：微软 Office 与 WPS」。

表里给了脚本的，**只准调用，禁止现写等价脚本**。本表不记个案数值（某份稿子的页码/线宽/体积一律进任务档案）。

**总入口（优先用它）**：`python scripts/docwk.py <子命令> …`。Windows 上若 `python` 不在 PATH，用启动器：有 `pwsh` 的机器 `pwsh -File scripts/docwk.ps1 <子命令> …`，只有 5.1 的机器 `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\docwk.ps1 <子命令> …`（客户端 5.1 默认 Restricted，直跑 `.ps1` 会被执行策略拦；v0.1.10 起 `docwk.py` 自起的 `.ps1` 子脚本一律自带 Bypass，壳按 pwsh→powershell→SystemRoot 固定路径兜底）——启动器按 `DOC_WORK_PYTHON` → 宿主捆绑解释器 → PATH 的顺序找；每个子命令都支持 `--help`。两条入口同一个解释器口径（v0.1.7 起）：直跑 `docwk.py` 时若本解释器缺核心库，它按同一候选序（`DOC_WORK_PYTHON` → 宿主捆绑 → PATH）找一个齐库的解释器**重跑一次**并打 `[PY]` 行；一台机器都没有齐库解释器时才原样跑、点名缺哪几库与补法。要固定解释器就设 `DOC_WORK_PYTHON`——它占候选序第一位，重解只会**走向它**（本解释器本来就齐库时不动）。注意：设了它不等于关掉重解，v0.1.8 起这句与实现对齐。 —— 顺序、参数、退出码、渲染通道降级都已固化：`doctor`（开局先测本会话能用哪条通道）/ `spec`（量规格）/ `check`（一条命令打完断言，可加 `--expect spec.json`）/ `render`（三级通道：Office COM（微软 Office 或 WPS，实际哪侧打印 `CHANNEL=word`／`CHANNEL=wps`）→ LibreOffice Kit → 系统 LibreOffice；降级会打印 `CHANNEL=`，**降级通道版式有差，必须写进交付说明**）/ `wps-convert`（WPS 自有格式与免 COM 的转换通道：CLI 优先、缺则退 COM 另存）/ `normalize` / `fill` / `pdf` / `pdf-render`（PDF 出整页图）/ `pdf2docx` / `toc-from-pdf` / `toc-patch` / `word-measure` / `pptx-measure`（2026-12-16 补：量测 ps1 的入口别名，自带 Bypass）/ `images` / `selftest` / `lint` / `regress`（名册回归，见 §4 末）/ `quick`（§0 轻档一键）/ `setup`（一键补依赖，--core 补核心档）/ `sweep`（插件卸载清场：dry-run 列三处残留，--yes 删戳认主的；宿主停用/卸载链实测不回调析构，第 11 份外部评测）。触发分层见 §4。下表各行=「该读什么＋该调什么」，具体脚本只是它的内部件。可选环境变量（脚本已实现）：`DOC_WORK_PYTHON`、`DOC_WORK_NODE`、`DOC_WORK_KIT_CLI`、`DOC_WORK_SOFFICE`、`DOC_WORK_LIBS`（PDF 扩展库目录）、`DOC_WORK_FIXTURES`、`DOC_WORK_TMP`（任务中间产物目录）、`DOC_WORK_SUITE`（`ms`/`wps` 整族切 Office 侧）、`DOC_WORK_OFFICE_APP`（钉到某个 ProgID）、`DOC_WORK_WPSCLI`（指到 kwpsconvert.exe）。读退码的坑（真机实测，第八份外部评测附注）：外层 `pwsh -Command` 的管道末端接 `Out-String` 时，**进程退码不再等于脚本 exit 码**（normalize 的 1、pptx-check 溢出的 1、toc-patch 形态错的 2 都被抹平成 0）——自己包壳验命令一律读 `$LASTEXITCODE`；入口/启动器/名册执行器都不经这条管道，无需操心。

| 我要做的事 | 必须先读 | 必须调用 |
|---|---|---|
| 量模板/目标文件的规格（含版心宽度、表宽溢出、缩进异常、未识别形态） | references/spec-sheet.md | `docwk.py spec IN.docx -o spec.json` |
| 填模板 / 逐段改文字 | references/cheatsheet.md 对应节 | `scripts/fill_docx.py IN.docx PACKS.json OUT.docx --packs --dry-run`（顺序固定，`--packs` 在末尾） |
| 判版式（封面、表格、分页） | references/formats/word.md | `docwk.py render IN.docx --out <任务目录> --pages 1` → `layout_probe.py`；走的是哪侧打印 `CHANNEL=word`／`CHANNEL=wps`（两侧都是真值通道、口径不同），两侧 Office COM 都不可用时才降级并打印 `CHANNEL=kit` 或 `CHANNEL=lo`（线宽/版式有差，须写进交付说明） |
| 目录页码回填 | references/formats/word.md「目录两遍法」 | `docwk.py word-measure 草稿.docx` 取实测页（转调 word_measure.ps1、自带 Bypass，`--app` 选侧；两侧口径有分页差，交付说明写走的那侧）→ `docwk.py toc-patch 草稿.docx pages.json 成品.docx`；只有「PDF 原件带书签且本机没 Office」才用 `toc-from-pdf`——无书签退 3 打 `NO_OUTLINE`，别拿它的空表去回填 |
| 手写过 pPr/rPr/tblPr/tcPr | — | `ooxml_normalize.py --check`（必须 0） |
| 用别人规定的模板写（填空 / 整册生成） | templates/README.md ＋ templates/_spec-template.json | 填空走 `fill_docx.py`；整册走任务目录里的 builder → Kit convert → `toc_from_pdf.py` → `toc_patch.py` |
| 缺图 / 有参考文档（教材、旧稿） | — | `ref_images.py` 抽图 + 图注对照表 |
| 收口核验 | references/verify.md | `docwk.py check 交付.docx --expect spec.json`（一条命令打完不变式＋期望值；整册另跑 `verify_format.py` 亦可） |
| **PPT** any | references/formats/pptx.md | `docwk.py pptx-spec`（盘版式/占位符）→ `pptx-fill`（按版式填，不手画）→ `pptx-check`（**溢出/越界用 COM 量，不渲图**）→ 真的要看图才 `pptx-render --pages 3,7`；可选外部工具 pptx-automizer（Node 库，克隆模板样页；需自备 Node 并自行安装，见 README 依赖矩阵），不用它也能靠 python-pptx ＋ COM 完成；宿主自带 office-pptx 一类官方文档时只作底层库说明 |
| **Excel** any | references/formats/xlsx.md | `docwk.py xlsx-spec`（盘表/公式/图表）→ 改完必跑 `xlsx-recalc`（Excel COM 真算一遍另存；仅 Windows＋Excel，无 COM 时如实报「未重算」，别拿缓存值当已验）→ `xlsx-check`（错误值/缓存过期/列宽截断/打印超宽，**不渲图**，易变函数已识别） |
| PDF 读原件／扫描件抽文本 | references/formats/pdf.md「定标三件套」 | `docwk.py pdf 原件.pdf -o 目录`（PDF 扩展库 pip 装进解释器，或把已含它们的目录指到 `DOC_WORK_LIBS`；缺库退 3 并给安装指引）；扫描件 `docwk.py ocr 扫描件.pdf -o 目录 [--pages 1,2]`——只承诺文本级：行序≠版面序 |
| PDF 保格式改内容 | references/formats/pdf.md「执行 B」 | `docwk.py pdf2docx 原件.pdf 工作.docx` → `docwk.py render` 对照原件页图 → `docwk.py fill` 逐段替换 → Word COM 导出（无 COM 时按 render 的降级通道走并在交付说明写明）；**禁止直接动 PDF** |
| PDF 只出不改 | references/formats/pdf.md | 优先宿主自带的官方导出通道（如 `office-export-pdf`）；要 Word 级版式走 Word COM `ExportAsFixedFormat`；两者都没有时系统 LibreOffice `soffice --headless --convert-to pdf` 兜底（版式有差须声明） |
| 翻车排查 | references/pitfalls.md | — |

**开工三问**（答案写进本次第一句回复）：① 有现成脚本吗（有则禁止现写）？② 有对应 cheat/坑文档吗？③ 都没有才自己写。 **落位**：一次性生成器与内容源进 `<任务目录>`（宿主自己定，可落到 `DOC_WORK_TMP`）；通用函数才补进 `scripts/` 并在脚本索引登记；任务个案数值进 `<任务档案目录>`（宿主自己的任务产物）。三者互不越界。

## 2. 骨架：四段 · 三相 · 两把尺

**四段**（顺序固定）：定标 → 备料 → 执行 → 收口。
- 定标：查能力与环境，量出规格表；一句话说清用什么写、用什么渲染、交什么格式；写不出目标的先报用户。
- 备料：列全同类数据的出现处与推断项，攒成变更包；包外无未知。
- 执行：只走副本、改前备份、按包批量落盘；任一中间态可独立重开。
- 收口：**先打收口三行（覆盖 / 未识别 / 口径）**，再断言一次全打、渲染按配额出齐、新名交付、可复资产归档。

**三相**（每段内部，禁相间穿插）：collect 采集（一次跑完落报告，破坏性动作先 dry-run）→ apply 修改（降序应用，防索引失效）→ audit 核验（断言一次全打、渲染一次出齐，再读图）。
**尺一·谁来做**：能写成代码的→脚本；只读、≥3 步、一句话说得清→子代理；口径决定与不可逆改动→主线程。**尺二·能不能批**：同操作×多对象、规则可代码化、对象互不依赖、可回退——缺一样别硬批；新任务类型先试点 3 个再放量。

## 3. 自证契约（脚本与核验的输出格式，不是纪律）

1. 每个探测/核验脚本必须打印三样：**扫到了什么（计数）／认不出的（unrecognized）／PASS 或 FAIL**；未识别非 0 或 FAIL 即退出非 0（`collect_spec` 的 `unrecognized`、`audit_docx` 的覆盖行、`verify_format` 的 FAIL 合计都是这个样子）。
2. **渲染类脚本必须断言图数 = 要的页数**；PNG 少一张也是失败，不许当成渲染成功。
3. 版式真值首选本机 **Office COM——微软 Word/PowerPoint 或 WPS 文字/演示（KWPS/KWPP）**（Windows 装了任一套即算）；其次 LibreOffice Kit；再次系统 LibreOffice（`CHANNEL=lo`）。`CHANNEL=word` 与 `CHANNEL=wps` 同属真值通道但**口径不同**，走的是 WPS 就要在交付说明写明按 WPS 口径。**LibreOffice 系（Kit/soffice）直渲 docx 不得作为版式判据**（会给无边框表格补灰线、丢细线）；只能用它时，把 `CHANNEL=` 写进交付说明。
3b. **PPT 判溢出/越界一律先走 COM 量测**（`pptx-check`，量级参考约 2 秒一册，示例值按你的机器实测为准），渲图只渲被点名的 ≤3 页；逐页 render+读图属禁止项。无演示类 COM（非 Windows，或微软与 WPS 两套都没装）时该判据失效——如实声明「溢出未经 COM 量测」，别默默出图；WPS 侧走 `WindowState` 而不是 `Visible`（见 references/environment.md）。
4. **声明层全绿 ≠ 对**：凡结论涉及线、缩进、表宽、折行、打印效果，必须有一条渲图或结构数值判据兜底。
5. 结论必须自证：探测脚本同时打印"我扫到几个容器/几张图/几页"，数字对不上就别下结论。

## 4. 准入判据（新经验只有两个出口）

一条新经验想进本技能，四条**全部**满足才收：
1. **模型自己碰不到**——跑一次就报错、看报错能自纠的（路径斜杠、忘了 Quit、编码），不写；
2. 是**静默假绿**（所有检查 PASS 结果仍错）或**环境常数**（推不出来的环境事实——数值类一律写成量法＋示例值，按读者机器实测为准）；
3. 能写出**探针**：一条命令/一个断言，能证明"基线是绿的、你真踩上它了"；写不出＝不收；
4. **不含个案**：某份稿子的数值、标题、页码、体积，一律进任务档案。

不满足 → 默认丢弃。首选出口是**改脚本**（修 bug、加断言），其次是 pitfalls.md 的一行（带探针），最后才是档案。
**修复入册（名册制）**：修的是脚本行为 → 判据进 `regress_manifest.json` 一格、输入快照拷进 `fixtures/`（**优先边界样本**——有特殊形态的文件才配入册，同类普通件不加）；判据用 contains/退码/体积，**不存像素金标**（防 Office 升级假红）。名册每格可写 `requires.caps`（word / kit / soffice / pymupdf 之类）：本机缺那条能力或缺样本即 SKIP 并说明原因，**不判红**——换台机器跑名册不该满屏假红。触发分层：日常文档任务**不跑**；改脚本小行为 `regress --cell <格>`；动框架/路由/入口 **改前改后各跑一次 `--full`**。交付说明没附名册输出＝不算修完——这条治「指哪修哪、框架越修越偏」。
**这条判据是刹车：默认动作是不写。**

## 5. 格式路由（执行段前读附件）

原则：**版式越承载信息，渲染越重**；同一改动不重复渲，一次出齐相关页再读图；声明类问题读结构断言，不靠截图。

| 格式 | 附件 | 断言层 | 渲染预算 |
|---|---|---|---|
| Word .docx | references/formats/word.md | OOXML 读断言 ＋ 版心/表宽/缩进数值 | 默认 0 页；**有封面/表格必渲第 1 页**，其余只渲风险点 |
| PPT .pptx | references/formats/pptx.md | OOXML 断言 ＋ **溢出必须渲染** | 改动页必渲 |
| Excel .xlsx | references/formats/xlsx.md | 单元格值/公式断言 | 0 页；含公式必过重算 |
| PDF | references/formats/pdf.md | 页数/书签/抽文本/内嵌图对账 | 模板类必渲原件首页对照 |

渲染落位：成品页图 → `<图片输出目录>`（带主题前缀，目录由宿主自己定）；中间产物 → `<任务目录>`（直调 Kit/LibreOffice render 时 `--output-dir` 必须是**尚不存在**的子目录——`docwk.py render`/`pptx-render` 的 Kit 腿已自己落 `out/_kit` 再搬图收口（第八份外部评测 P1-2：以前传已存在目录会 EEXIST 空手退 3），手工调 kit 才需要守这条）。

## 6. 铁律

- **既有文件的惯例压倒本技能**：编辑模板/在产文件先摸清它自己的约定，照它来，本技能只兜底。
- 只走副本：原件只读；改前备份到 `<备份目录>` 带时间戳（目录由宿主自定，建议在任务工作区之外）；交付用新名。
- 忠实模板：配色、分节、母版、嵌入图片逐项保留；模板没有的不自加。
- 不许代填：封面日期、签名等事实性空缺留空，列成待填清单交回用户。
- 交付格式对齐原模板；写不出该格式时先说明并给替代名，用户确认后才改。
- 指针自检：交付前 grep 一遍全部章节/页引用，断链算不过关。
- 改稿须真实：术语、数据查证后写准确；推断来的细节要标注并请用户确认。
- 一次性产物不留：中间文件、临时页图、抽包，交付后清理（留证据的另存档案）。

## 7. 按需加载

| 阶段 | 读什么 |
|---|---|
| 定标 | references/environment.md（跨机器环境自查＋通道矩阵）、references/spec-sheet.md、`collect_spec.py` |
| 备料/执行 | references/cheatsheet.md（按格式查代码）、references/formats/\<格式\>.md、`fill_docx.py` |
| 收口 | references/verify.md、`audit_docx.py`、`verify_format.py`、references/dossier.md |
| 套模板 | templates/README.md → templates/_spec-template.json → templates/_dossier-template.md |
| 事后查 | references/pitfalls.md（静默假绿与禁区，每条带探针） |
| 同类旧账 | `<任务档案目录>`（那套模板量好的数值与口径，属宿主自己的任务产物，不在本仓库） |

## 8. 脚本索引（`scripts/`）

| 脚本 | 用途 | 失败判据 |
|---|---|---|
| **docwk.py** | **总入口**：doctor / quick / spec / check / render / wps-convert / normalize / fill / toc-* / pdf / pdf-render / pdf2docx / ocr / pptx-* / xlsx-* / images / selftest / lint / regress / setup（一键补依赖，转调 setup_pdf.ps1＋setup_probe.py：先探现成库缺才装，默认扩展六库、--core 补核心六包）/ sweep（卸载清场，只删戳认主目录） | 子命令退出码（1 断言红、3 无图或缺库、4 COM 不可用、5 扫描件超范围〔quick〕；setup 三镜像皆败退 1） |
| office_suite.ps1 ＋ wps_convert_com.ps1 | Office 套件适配层：把微软 Office 与 WPS（KWPS/KET/KWPP）在 ProgID／进程名／静默方式／僵尸判据四处的差异判一次给调用方（`Resolve-OfficeTarget`/`New-OfficeApp`/`Stop-OfficeGhost`，word_pagepng / word_measure / xlsx_recalc / pptx_measure 都点它；归属只按 CLSID 全长、可用性以真起一次为准）；`wps_convert_com.ps1` 用 COM 另存 WPS 自有格式（入口 `wps-convert`） | 无可用 COM 退 4；`WPS_ERR` 行；stderr 打 `SUITE=`/`OFFICE_NEWPID=`/`GHOST_HOLD=`/`GHOST_CLEAN=` |
| regress_manifest.json ＋ `fixtures/` | 名册：历史翻车样本快照×判据（域×格），`docwk.py regress` 读它跑矩阵；每格可写 `requires.caps` | 红一格退 1；缺能力或缺样本 SKIP 不判红 |
| fill_docx.py | 按变更包逐段替换（先 `--dry-run`） | 未命中处数、dry-run 改动数 |
| audit_docx.py | 断言一次打完 + 覆盖行（25 项） | 总失败项 ≠ 0 |
| verify_format.py | 不变式：大纲/定序/括号/标点/图注引用/PAGE 域/未识别/表宽/缩进 | FAIL 合计 ≠ 0 |
| word_pagepng.ps1 ＋ pdf2png.py | Word/WPS 文字导出指定页 PNG（`-App auto` 先 Word 后 KWPS；仅 Windows＋任一套件）；PDF→PNG 那一步由 pdf2png.py 干（有 Kit 用 Kit，没 Kit 用 PyMuPDF，版面仍是 Word 定的）；`pdf-render` 也走它 | 图数不足退 3、COM 不可用退 4、缺库退 4 |
| word_measure.ps1 | Word/WPS 文字实测页数/标题页码/封面折行/列宽（`-App` 选侧；仅 Windows＋任一套件） | PAGES≤0 退出 3 |
| layout_probe.py | 像素探测：线长/越界/居中/折行（判线端对齐传 `--checks hlines`，hlines 是输出组名） | 与期望不符 |
| toc_from_pdf.py / toc_patch.py | PDF 书签取页码 / 回填 `__PG__`。书签 dest 认 `/Dest` 与 `/A(GoTo)` 两种形态；无书签退 3 打 `NO_OUTLINE`、页树不可退 3 打 `PDF_NO_PAGETREE`、页码全空退 3——**都不产空表**（第八份外部评测 P1-1：此前带病发版） | 页码差 1 即重取；pages.json 形态不符直接退 2（带 usage，不再抛 traceback） |
| ooxml_normalize.py | 修 OOXML 子元素定序 | `--check` 违规 ≠ 0 |
| docx_helpers.py | 工具库（字体/段落/表格定宽/定序插入） | — |
| ref_images.py | 从参考文档抽图 + 图注对照 | 抽图数 vs 文档图片数 |
| pdf_probe.py | PDF 三件套：页数/逐页字数/内嵌图（pypdf 读不动自动换 pymupdf，打 `ENGINE=fitz(fallback)`） | 缺库退出 3；两把都读不动 FAIL 退 3；页数/图数对不上 |
| ocr_doc.py | 扫描件 OCR 逐页→pXX.txt＋report.json（rapidocr 离线可用，零下载） | 整册 0 字 FAIL 退 1；缺库退 3；金标格 ocr-golden 在名册 |
| pptx_probe.py | 盘 PPT：版式/占位符/字体/图片 DPI/每页字数 | 读不到或解析失败 |
| pptx_check.py | PPT 断言：空占位符/整册手画/溢出/越界/字体/DPI（默认不渲图） | FAIL ≠ 0 |
| pptx_measure.ps1 | PowerPoint/WPS 演示 COM 量文字溢出与越界（`BoundHeight` 两侧都有；KWPP 不支持写 `Visible`，改判 `WindowState=2`；秒级一册〔示例值〕，替代逐页读图；仅 Windows＋任一套件） | 退出 4＝COM 不可用 |
| pptx_fill.py | 按版式占位符填页（内容包 JSON，超长自动分页） | 未填 >0 |
| xlsx_probe.py | 盘 Excel：工作表/公式/错误值/图表/列宽/合并 | 读不出或解析失败 |
| xlsx_check.py | Excel 断言：错误值/公式缓存/缓存过期/列宽截断/打印超宽 | FAIL ≠ 0 |
| xlsx_recalc.ps1 | Excel/WPS 表格 COM 重算整本并存副本（判缓存是否旧值的唯一真值来源；相对输出自动归一绝对路径，诊断走 stderr；仅 Windows＋Excel 或 KET） | 退出 4＝COM 不可用或落点缺失 |
| 可选外部工具：pptx-automizer | 克隆模板样页并替换文本/表/图/图表（Node 库，需自备 Node 并自行安装，见 README 依赖矩阵；不用它也能靠 python-pptx ＋ COM 完成） | AUTOMIZER_FAIL |
| skill_lint.py | 本技能自身守门：交叉引用、个案数值、探针字段、脚本自证、字节码卫生 | 违规 ≠ 0 |
