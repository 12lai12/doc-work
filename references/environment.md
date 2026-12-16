# 定标段 · 环境自查手册（跨机器）

服务于：定标段。过关判据 = 一句话能说出用什么渲染、用什么写、交付什么扩展名。凡本文出现的数值都是**量级示例**，按你的机器与模板实测为准。

## 解释器来源：先确认，别凭记忆填
- 先确认 python 从哪来：**宿主捆绑解释器 / 系统 python / venv**，三选一记进本轮口径，别凭记忆填路径。（在 DSH 宿主里可用 `load_workspace_dependencies` 现取捆绑 python 与自带库版本，其他宿主用 `python -c "import sys; print(sys.executable)"` 自证。）
- 脚本入口已固化优先级：`python scripts/docwk.py …`；Windows 上 `python` 不在 PATH 时走启动器——机器有 `pwsh` 用 `pwsh -File scripts/docwk.ps1 …`，只有 5.1 就用 `powershell -NoProfile -ExecutionPolicy Bypass -File scripts\docwk.ps1 …`（客户端 5.1 默认 Restricted，裸 `-File` 会被执行策略拦），按 `DOC_WORK_PYTHON` → 宿主捆绑解释器 → PATH 找。也可用环境变量直接钉死：`DOC_WORK_PYTHON=<解释器绝对路径>`。
- **子脚本不用你操心策略（v0.1.10 起）**：`docwk.py`/`pptx_check.py`/`xlsx_check.py` 起 PowerShell 一律带 `-ExecutionPolicy Bypass`，壳解析统一为 `pwsh → powershell → %SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe`；`doctor` 的 `SHELL` 行打印本轮用的壳与无旁路策略，被组策略（MachinePolicy）锁死的机器 setup 会点名这条而不是误报网络。
- **两条入口同一个解释器口径（v0.1.7 起）**：直跑 `docwk.py` 时本解释器缺核心库（docx/pptx/openpyxl/pypdf），会按上面同一候选序找一个齐库解释器重跑一次并打 `[PY]` 行；一台机器都没有齐库解释器时才原样跑并报缺库。`DOC_WORK_LIBS` 视为「你在自己管依赖」，不重解；`DOC_WORK_PYTHON` **不是关掉重解**，它只是把候选序第一位换成它——当前解释器缺库时仍会打 `[PY]` 走向它。`doctor` 不重解（它要如实报当前解释器）；`PYLIBS` 行现在逐库实测，不再只报库目录。
- 找不到某工具先怀疑是宿主实现换了名字或方式，别急着重试、别急着安装。

## 渲染/转换三级通道
`docwk.py render` 已固化顺序，**每次实际走哪条会打印 `CHANNEL=`**：

1. **① Office COM**（Windows 且装了 Microsoft Office 或 WPS）→ 微软侧打 `CHANNEL=word`、WPS 侧打 `CHANNEL=wps`，两侧都算版式真值（2026-12-16 双套件实测，见下「Office COM：微软 Office 与 WPS」节）。
2. **② LibreOffice Kit**（DSH 桌面端自带的无头渲染库；其他机器可用 `DOC_WORK_KIT_CLI` 指到 kit 的 `cli.js`）→ `CHANNEL=kit`。
3. **③ 系统 LibreOffice**（`soffice --headless` 转 PDF ＋ PyMuPDF 光栅化）→ `CHANNEL=lo`。

- **②③是降级通道，线宽/灰线/分页与 Word 有差，必须把 `CHANNEL=` 写进交付说明**，别让读者拿 Kit 图去对 Word 版式。
- 开局先跑 `docwk.py doctor`：打印 `WORD_COM / KIT / SOFFICE / PYLIBS / PDFLIBS / 建议通道`，据此决定走哪条；`CHANNEL=none` 表示三条都不通，装任一个（见 README 依赖矩阵）。
- 对照两条通道判同一页：`docwk.py render IN.docx --out <任务目录> --pages 1` 看 `CHANNEL=word`，再 `$env:DOCWK_FORCE_KIT='1'` 后重跑（bash 系用 `DOCWK_FORCE_KIT=1`）看 `CHANNEL=kit`。

## LibreOffice Kit（通道②）
- Kit 是宿主/库形态，**不要写死 node 与 cli.js 的绝对路径**：指向 cli.js 用 `DOC_WORK_KIT_CLI=<绝对路径>\cli.js`（Node 本体可用 `DOC_WORK_NODE` 指定）；DSH 桌面端自带 Kit，脚本能自动探测到，非 DSH 环境没有它也照常工作（走 Word / 系统 LibreOffice）。
- 命令形态：`render --input <file> --output-dir <新目录> [--dpi 300] [--pages "1,2"]`；`convert --input <office文件> --output <新.pdf>`。
- **`--pages` 只认逗号列表或 all，不认区间**：`--pages 1-2` 报 `--pages must be all or comma-separated one-based page numbers`；要 1~3 页就写 `1,2,3`——`word_pagepng.ps1` 内部已把区间展开。
- **`--output-dir` 必须是尚不存在的目录**：已存在即报 `EEXIST: file already exists, mkdir`，失败退出码 1。先建父目录再渲。
- **中文路径可直接喂 Kit**（十余次实测：中文文件名的 docx/pdf 全部成功，无编码问题）。「先 ASCII 化」那条只对**别的外部工具**报编码/路径错时适用，别预先把 Kit 的输入复制一遍。
- 格式支持：**.doc→.docx 可以**（带嵌入图的 .doc 样本转出段数与图数正常）；**docx→.doc 不行**（`unsupported-format`）。所以「原件是 .doc」时先转 docx 再量、再交付 docx。
- 每次 convert 都会回 `missingFonts: ["Courier"]` 一类噪声（文档里没有该字体），不影响结果，别为它折腾字体。
- Kit 没有 docx→doc（报 unsupported-format）。原件是 .doc 时：先 Kit/LibreOffice 转 docx 干活，**交付时用 Word 另存回 .doc**（见下「支持矩阵」）；只有 Word 也不可用时才交 .docx 并先报用户确认。
- pdf→txt、pdf→docx 不支持（PDF 转 docx 用 pdf2docx 库，见 `formats/pdf.md` 与下「依赖矩阵」）。
- **别默认 pandoc 存在**：很多机器没装（探针：`Get-Command pandoc` / `which pandoc`，为空就是没有）。抽文本用 python-docx / pdf_probe.py / openpyxl，别写 pandoc 命令。
- 要「标题→真实页码」：优先用 Office COM 实测（Word 或 WPS 文字的 `Range.Information(3)`，见 `cheatsheet.md` D 节）；两侧 COM 都不可用时降级为 Kit/LibreOffice 转 PDF 读 `/Outlines`（`toc_from_pdf.py`），不需要截图、不需要 OCR——但**这套页码是降级通道口径，须写进交付说明**。

## 系统 LibreOffice 通道（通道③）
- 常见安装位置——Win：`%ProgramFiles%\LibreOffice\program\soffice.exe`（32 位装在 `%ProgramFiles(x86)%` 下）；macOS：`/Applications/LibreOffice.app/Contents/MacOS/soffice`；Linux：发行版包名（`apt install libreoffice` / `dnf install libreoffice` / `snap install libreoffice`）后 `soffice` 在 PATH。
- 一条命令验证存在：`soffice --version`（PowerShell 亦可 `Get-Command soffice`）。不在 PATH 就用 `DOC_WORK_SOFFICE=<soffice 绝对路径>` 指给脚本，脚本顺序为 `DOC_WORK_SOFFICE` → PATH → 各平台常见位置。
- 命令形态：`soffice --headless --convert-to pdf --outdir <目录> <文件>`；`docwk.py render` 的通道③即「转 PDF ＋ PyMuPDF 逐页光栅化」，打印 `CHANNEL=lo`。
- **风险与应对**：LibreOffice 的版式/分页与 Word 可能不一致（字体替换、行距、表格断页）。**页码以 Office COM（Word / WPS 文字）为准**；两侧 COM 都没有时只能用 `toc-from-pdf` 口径回填，并在交付说明写明「页码来自 LibreOffice 渲染，与 Word 打开可能有 1 页级差异」。首版交付前最好请用户用 Word 打开确认一次页码。
- headless 并发要注意同用户 profile 锁：多条转换串行跑，或各自指定独立 `-env:UserInstallation=<目录>`。

## Office COM：微软 Office 与 WPS（仅 Windows）

> **结论更替**：旧版此处写「别拿 WPS 当 Word 用」（把 WPS 顶替判成 COM 不可用），**2026-12-16 实测推翻**——一台同装两套的机器上，WPS 三件套覆盖了版式量测的四条 COM 通道（导 PDF／实测页数与字数／公式重算／文本溢出）。这句话留着是为了留痕，别再照它判环境。

- **本节点全部只适用于 Windows。** macOS/Linux 无 COM，直接走通道②③；下面的实操纪律在 Windows 上仍然有效。

### 装了哪套：判族只认 CLSID 全长，可用性必须真起一次
- 一条命令看全套：`python scripts/docwk.py doctor` —— `OFFICE = 微软侧 … | WPS 侧 …`（逐 ProgID 真起一次）、`WORD_COM`（连这轮走的是哪一侧一起报）、`WPSCLI` 三行就是本机口径。
- 手工探针（别照抄别人的结论）：
  ```powershell
  foreach ($p in 'Word.Application','Excel.Application','PowerPoint.Application',
                  'KWPS.Application','KET.Application','KWPP.Application') {
    $c = (Get-ItemProperty "Registry::HKEY_CLASSES_ROOT\$p\CLSID" -EA SilentlyContinue).'(default)'
    "$p -> $c" }
  ```
  WPS 的注册常只写在当前用户视图：HKCR 读不到时再试 `HKCU\Software\Classes`、`HKLM\SOFTWARE\Classes` 与 WOW6432Node 下的同名键（适配层四个视图都走一遍）。
- **ProgID 名册（2026-12-16 实测）**：WPS 是 `KWPS.Application` / `KET.Application` / `KWPP.Application`。旧文档写的 `ET.Application`、`WPP.Application` 实测根本没注册——写的正是这两个错名；适配层仍把它们列为次选，只为兼容更早版本。
- **能判族的只有 CLSID 全长比对**（实测）：

  | 角色 | 微软 ProgID → CLSID | WPS ProgID → CLSID |
  |---|---|---|
  | 文字 | `Word.Application` → `{000209ff-0000-0000-c000-000000000046}` | `KWPS.Application` → `{000209ff-0000-4b30-a977-d214852036ff}` |
  | 表格 | `Excel.Application` → `{00024500-0000-0000-c000-000000000046}` | `KET.Application` → `{45540001-5750-5300-4b49-4e47534f4655}` |
  | 演示 | `PowerPoint.Application` → `{91493441-5a91-11cf-8700-00aa0060263b}` | `KWPP.Application` → `{44720441-94bf-4940-926d-4f38fecf2a48}` |

  Word 与 KWPS 的 CLSID **前缀相同（都以 `000209ff` 开头）、只差后缀**，比前缀必漏，整串比（大小写归一）才算。反向也成立：微软 ProgID 的 CLSID 落在上表第一列＝真微软，不在＝被 WPS 顶替。CLSID 完全读不到时不武断，按 WPS 侧保守处理再靠起进程验证——误判方向不对称：把 WPS 当微软，脚本就会按微软那套进程名收拾僵尸，等于替用户关文档（见 `pitfalls.md`）。
- **`app.Name` 与 `app.Build` 都不能判族**（实测）：WPS 上 `Name` 是仿冒的——KWPS 返回 `Microsoft Word`、KET 返回 `Microsoft Excel`、KWPP 返回 `Microsoft PowerPoint`；`Build` 两侧格式还不统一（Word=`16.0.20625`、KWPS=`12.1.0.30321`，看着能分，但表格侧只剩裸构建号：Excel=`20625`、KET=`30321`）。`Version` 主号大致能分（本机 KWPS=`12.0`、Word=`16.0`），但不作为判据。
- **可用性判据＝真起一次。** WPS 的 `LocalServer32` 在 HKCR / HKCU / HKLM / WOW6432Node 四个视图里全都查不到，而 KWPS/KET/KWPP 都能正常激活干活。社区两个项目（TTNAN/wps-agent-skills、jjchen17/wps-cli）都拿「ProgID→CLSID→LocalServer32→exe 存在」整条链当健康线，这类机器上会全员假阳性。本技能把整条链降级为诊断信息，**激活成功才是判据**；CLSID 读得到却是零值 GUID 时另报 `OFFICE_BROKEN`——那是 WPS 自动更新把 COM 注册写坏的形态（激活报 `80040154`），提示修 WPS 安装，不是提示装 Office。

### 两侧差异：集中在四处，适配层判一次
差异全部收在 `scripts/office_suite.ps1`（`Resolve-OfficeTarget` / `New-OfficeApp` / `Stop-OfficeGhost`），调用方只按返回的 `Family` 分支，不各自猜：

| 差异 | 微软 Office | WPS | 为什么要统一在这儿判 |
|---|---|---|---|
| ProgID | `Word/Excel/PowerPoint.Application` | `KWPS/KET/KWPP.Application` | 纯 WPS 机器上老写法把四条 COM 通道全判不可用，只能退 LibreOffice 估算 |
| 进程名 | `WINWORD` / `EXCEL` / `POWERPNT` | `wps` / `et` / `wpp` | 收尾与按名计数换的不仅是名字，见第 4 行 |
| 静默方式 | `Visible=$false` 三件套通用 | 文字/表格侧 `Visible` 可用；**演示侧写 `Visible` 直接抛「Unexpected HRESULT」**，改判 `WindowState=2`（置 2 后开文档零可见窗口，实测） | 别把 KWPS/KET 的 `Visible` 一并禁掉，那是白丢静默能力 |
| 僵尸判据 | 「空标题或纯应用壳标题＝没开文档」可按名收拾 | **常驻多个无窗口实例**（实测开局就有 6 个 wps.exe：托盘驻留、云同步、半退会话都算），只收拾本次新增 PID，无回执一个都不杀 | 照搬微软判据＝替用户关掉他正在编辑的文档 |

- 实测一次 KWPS 激活新起 2 个 PID，`Quit` 只收这两个、用户原有实例无损；但偶尔 `Quit` 后仍残留 `wpp`/`wps` 进程，**收尾必须靠本次 PID 回执**（脚本的 `-PidFile`）。
- 典型失败也可能不是「没装」而是沙箱受限：受限执行模式禁命名管道与跨进程 RPC，COM 激活报 `80080005 CO_E_SERVER_EXEC_FAILURE` 或 `0x800A13E9`——两侧同病。受限时按各通道降级（版式→②③；页码→PDF `/Outlines`；重算→见 xlsx 节），要 COM 就得放权到不受限的执行模式，不是装软件。
- 用 COM 的规矩不变：`DisplayAlerts=0`、**只读打开**（`Documents.Open(p,$false,$true)`）、`finally { $office.Quit() }` ＋ `ReleaseComObject`；只 Close 会留进程锁文件。进入脚本前只收拾**微软族**的无窗口残留，WPS 族不按名收拾（见上表第 4 行）。

### 各自可用能力（2026-12-16 逐项实测通过）
- **KWPS（WPS 文字）**：`Version`、`Visible=$false`、`DisplayAlerts`、`Documents.Open` 四参、`Repaginate`、`ComputeStatistics(2)/(0)/(3)`（页数/字数/字符数）、`Tables`/`Sections`/`InlineShapes`、`Range.Information(3)`、`ExportAsFixedFormat` 六参出 PDF（与 Word 导出的 PDF 字节数一致）、`SaveAs2` 存 `.doc`/`.rtf`/`.wps`。
- **KET（WPS 表格）**：`Workbooks.Open`、`CalculateFullRebuild`、`Calculate`、`UsedRange`、`SaveAs(51)`。
- **KWPP（WPS 演示）**：`Presentations.Open` 四参、`WindowState` 读写、`TextFrame2.TextRange.BoundHeight`（溢出检测不必降级）、`Slide.Export` 出 PNG；`Visible` 见差异表第 3 行。
- **微软 Office**（沿用原结论）：`Word.Application` 创建＋读 `Version`；只读打开 docx、`ComputeStatistics(2)` 取页数、`(0)` 取字数、`ExportAsFixedFormat` 导 PDF、`SaveAs2(…,0)` 另存 **.doc**；`Excel.Application` 打开 xlsx＋`CalculateFullRebuild`；`PowerPoint.Application` 打开 pptx＋`Slides.Count`。任一项红就是本机能力缺，记进 doctor 结论，别硬试第二遍。
- 入口不变：`docwk.py render` / `word_measure.ps1` / `word_pagepng.ps1` / `xlsx_recalc.ps1` / `pptx_measure.ps1` 都已接适配层，四条量测通道在纯 WPS 机器上同样可用；要指定哪一侧用 `DOC_WORK_SUITE=ms|wps` 或 `DOC_WORK_OFFICE_APP=<ProgID>`（脚本参数侧是 `-App`）。
- **耗时量级（示例值，按你的机器实测为准）**：Word/KWPS 打开＋`Repaginate`＋取页数＋导 2 页 PDF ≈ 5 秒；表格打开＋`CalculateFullRebuild` ≈ 2 秒；演示打开＋`Slides.Count` ≈ 3 秒。超 60 秒未返回就按本次 PID 收掉重试一次，仍不行改走降级通道。量法：`Measure-Command { … }`。

### 免 COM 的第二条通道：WPS 自带命令行转换器
- 入口必须是 `office6\kwpsconvert.exe`。**直调同名功能的 `wpscli.exe` 会被「parent process is not signed by ZhuHai Kingsoft」拒**（父进程签名校验），换 kwpsconvert 入口才通（实测）。
- 子命令（`--help` 实测）：`word2pdf` / `excel2pdf` / `ppt2pdf` / `word2photo` / `pdf2word` / `pdf2excel` / `pdf2ppt` / `pdf2md` / `pdf2txt` / `pdf2ofd` / `ofd2pdf` / `caj2pdf` / `pdfinfo` 等；`word2pdf` 明写吃 `.docx/.doc/.dot/.rtf/.wps/.wpt`，支持 `--range`。
- 实测：docx→pdf 约 1.07 秒；`pdfinfo` 本地数页得 `page_count=7`，与 Word／KWPS COM 的页数口径一致（示例值，按你的文件与机器重测为准）。
- 定位安装目录靠注册表 `App Paths\wps.exe` 的默认值（实测：卸载项的 `InstallLocation` 为空、`DisplayIcon` 只给到上级目录，只有 App Paths 给到可执行文件全路径）；也可用 `DOC_WORK_WPSCLI` 直接指到 `kwpsconvert.exe`。
- 入口：`docwk.py wps-convert IN [--to pdf|docx|xlsx|pptx|photo] [-o OUT]`——CLI 优先、缺则退 COM 另存，成功分别打 `CHANNEL=wps-cli` / `CHANNEL=wps-com`。
- 官方口径：CLI 文档 https://global-static.wpscdn.com/wpscli/install.md 、开源公告 https://bbs.wps.cn/topic/85730 、产品页 https://www.wps.ai/en-us/wps-ai-features/wps-cli/

### 口径与降级规则
- **页码与版式以「实际命中的那一侧 Office COM」为准**：`docwk.py render` 走微软打 `CHANNEL=word`、走 WPS 打 `CHANNEL=wps`，两条都算真值通道；Kit／系统 LibreOffice 仍是降级通道（`CHANNEL=kit|lo`）。
- **`CHANNEL=wps` 的交付说明照这个写法**：「页码/版式取自 WPS 文字（KWPS）口径，与 Microsoft Word 可能存在分页差」。复杂中文文档两侧是否逐页一致**未验**（见下「待验证」），别写成「与 Word 一致」。
- 口径对照（2026-12-16 实测，三个样本）：同一份 docx 在 Word 与 WPS 上的页数／字数／字符数**逐项相同**；复杂文档未验。不一致时把差值写进交付说明，不追平。
- **文件侧也要对账（重要，别漏）**：同一份 docx 用 Word 另存 → `docwk.py normalize --check` 报 0 违规；经 KWPS `SaveAs2` 存一遍 → 报 238 违规，全部是 `styles.xml` 里 `rPr` 下的 `w14:textFill`（`word/2010/wordml` 扩展位，位置合法）。已修：定序判据只认 `w:` 命名空间，扩展元素原地保留并输出 `EXT` 计数行。细节与探针见 `formats/word.md`。
- WPS 自有格式（`.wps`/`.et`/`.dps`）转成可继续编辑的 Office 文档走 `docwk.py wps-convert`（COM 另存；实测给码 16 出 docx，往返后页数/字数与原件一致）；python-docx 一类库仍然读不了这些二进制格式。
- 要 .doc 交付：Word `SaveAs2($out, 0)` 或 KWPS `SaveAs2` 实测都可以；Kit 依旧做不了 docx→.doc（见上「支持矩阵」）。

### 待验证（下面这些没验过，别当已验）
- 只装 WPS、没有微软 Office 的机器上 `Word.Application` 是否被 WPS 顶替——两套都装的机器验不出这一种；判族按 CLSID 全长兜底已覆盖两种情形。
- 复杂中文文档（域、自动目录、题注、文本框、竖排）上 Word 与 WPS 的分页差。
- WPS 个人版与专业版／政企版的 COM 能力差异。
- WPS 自动更新把 COM 注册写断的复现（TTNAN 有真机记录：ProgID 键在、CLSID 为零值、激活报 `80040154`）。
- `.wps` 的原生存盘格式码（只验过 `SaveAs2` 给码 16 出 docx、不给码按扩展名推断）。

### 借鉴来源（照抄结论前先读原帖）
- TTNAN/wps-agent-skills（MIT）、jjchen17/wps-cli（MIT）、lc2panda/wps-skills（MIT，Windows 侧同样走 PowerShell＋COM）；市场插件 dsh-office（copylee711）、docx-lab-plugin（eljcf）、dsh-plugin-dxpdf。其中 dsh-office 的 `MainWindowHandle==0` 判僵尸思路与「已打开文档留在其所在套件」的语义被本适配层采纳。
- 以上「实测」都出自 2026-12-16 一台同装 Microsoft Office 16.0.20625 与 WPS 12.1.0.30321 的机器；换版本先复验。字体口径另见金山官方说明 https://www.wps.cn/article/wps-word-ziti-jianrong.html

## Kit / LibreOffice 支持矩阵
- `.doc → .docx` ✅、`.docx → .pdf` ✅、`.xlsx → .pdf` ✅、`.pptx → .pdf` ✅；**`.docx → .doc` ❌**（`unsupported-format`）。
- 所以「原件是 .doc 要交 .doc」时：先转 docx 干活，**交付时用 Word 或 WPS 文字的 `SaveAs2($out, 0)` 另存回 .doc**（两侧实测都行，2026-12-16）；别报「写不出该格式」。
- 系统 LibreOffice 反而能做 docx→doc（`--convert-to doc`），但这是「Word 也不可用」时的末路选项：版式有差，交前须报用户确认。
- Kit 回 `missingFonts:["Courier"]` 一类是噪声（文档里没有该字体），不影响结果。
- 矩阵是**通道能力**层面的通则；具体到你手上的文件，用 `docwk.py render` / `soffice --convert-to` 各跑一次自证。

## 依赖矩阵（Python 库）
**① 三件套读写——`pip install` 即装即用：**

| 库 | 用途 | 探针 |
|---|---|---|
| python-docx | docx 读写 | `python -c "import docx; print(docx.__version__)"` |
| openpyxl | xlsx 读写 | `python -c "import openpyxl; print(openpyxl.__version__)"` |
| python-pptx | pptx 读写 | `python -c "import pptx; print(pptx.__version__)"` |
| lxml | OOXML 底层 | `python -c "import lxml.etree"` |
| Pillow | 像素/图片 | `python -c "import PIL; print(PIL.__version__)"` |
| pymupdf | render 光栅化（当前唯一后端）、pdf 探测兜底 | `python -c "import pymupdf; print('OK')"` |

**② PDF 扩展（`requirements-pdf.txt`）——按需装：`docwk.py setup` 一键（先探现成库，缺才装），或把已含它们的目录指到 `DOC_WORK_LIBS`：**（pymupdf 已升核心档，不在此列）

| 库 | 子命令 | 探针 |
|---|---|---|
| pypdf | `pdf`（默认引擎） | `python -c "import pypdf"` |
| pdfplumber | 表格抽取 | `python -c "import pdfplumber"` |
| pdf2docx | `pdf2docx` | `python -c "import pdf2docx"` |
| reportlab | 生成 PDF | `python -c "import reportlab"` |
| rapidocr（旧名 rapidocr-onnxruntime 亦可） | `ocr` | `python -c "import rapidocr"` |
| docxtpl | 模板循环渲染（可选） | `python -c "import docxtpl"` |

- **两套解释器＝两份依赖**：PATH 上的 python 与宿主捆绑的 python 常被交替使用（手敲 `python …` 走 PATH；启动器 v0.1.4 起捆绑优先，只装 PATH 一边就会出现「同一个技能两台行为不一样」。推荐把库补进捆绑解释器（`docwk.py setup` 即装向它），或用 `DOC_WORK_PYTHON` 钉死一套。
- **`pip install -r requirements.txt` 装完必须能 import 到脚本用的名字**：包名与 import 名不总是一回事（`python-docx`→`docx`、`rapidocr` 旧名是 `rapidocr-onnxruntime`）。本仓库用 `skill_lint.py` 第 8 条把两者对起来，改依赖就跑 `python scripts/skill_lint.py`。
- **写环境变量别用 `setx`**：值里的反斜杠成串丢失（实测过）。改用正斜杠路径 + `[Environment]::SetEnvironmentVariable('DOC_WORK_KIT_CLI','D:/path/lib/cli.js','User')`，重启宿主生效；临时验证用 `$env:DOC_WORK_KIT_CLI='...'`。
- **镜像整仓取源要逐文件校验**：直连被阻断时拉镜像 zip（README「取源」），再拿 jsDelivr 的文件清单比**文件数与字节数**，缺/差/多三项为空才算拿到完整仓库——镜像下载最怕缺文件不报错。
- **`ModuleNotFoundError` 先怀疑路径没加，不是「没装」**：PDF 扩展可装在解释器 site-packages，也可放独立目录用 `DOC_WORK_LIBS=<目录>` 指过来（多解释器/无法联网时最省事）。探针：`python -c "import sys; print(sys.path)"` 看目标目录在不在里面。
- 缺库时相关子命令**退 3 并打印安装指引**，不会静默跳过。
- **import 名**：PyMuPDF 用 `pymupdf`（`fitz` 是旧别名，会打 FutureWarning）。
- `requirements.txt` 片段可直接抄：
  ```text
  python-docx>=1.1
  openpyxl>=3.1
  python-pptx>=1.0
  lxml
  Pillow
  # PDF 扩展（按需）
  pymupdf
  pypdf
  pdfplumber
  pdf2docx
  reportlab
  rapidocr
  ```
- 整包离线装到独立目录（无网/多机复用）：`python -m pip install --target <libs目录> pymupdf pypdf pdfplumber pdf2docx reportlab docxtpl`，然后 `DOC_WORK_LIBS=<libs目录>`。**换解释器或升级 Python 后要重装一次**——C 扩展跟版本走，漂移会导致 import 失败。
- Kit 找不到时：`doctor` 的 `KIT = missing` 只代表没探到。DSH 桌面端自带 Kit，装在非系统盘时从环境变量根探不到（v0.1.1 起补了多盘探测），仍缺就手工指路：`DOC_WORK_KIT_CLI=<DSH安装目录>/resources/app.asar.unpacked/dsh/node_modules/@deepseek-ai/libreoffice-kit/lib/cli.js`（正斜杠，别用 setx）。
- 一条命令体检：`python scripts/docwk.py doctor` 的 `PDFLIBS` 行列出本机认到的库，`none` 即 `render` 出图与 `pdf` / `ocr` / `pdf2docx` 会退 3/4——`docwk.py setup` 一键补。

## 网络（装库/取原文前先看一眼）
- 装库前先估网络：pypi 官方源在部分网络反复断流（0.x MB/分钟、resume 后仍停滞）。装前估耗时、设超时，停滞即止损，别把任务挂在下载上；可换就近镜像（如清华 `-i https://pypi.tuna.tsinghua.edu.cn/simple`，60MB 量级约 2 分钟，示例值按你的网络实测为准）。
- 取 GitHub 原文若遇 `raw.githubusercontent.com` 解析不通（curl exit 6）、`github.com` 页面超时，走 jsdelivr 镜像：`https://cdn.jsdelivr.net/gh/<owner>/<repo>@<branch>/<path>`；整仓则走 `https://gh-proxy.com/https://github.com/<owner>/<repo>/archive/refs/heads/main.zip`（取完按上一条逐文件校验）。
- **一个镜像不通不代表没网**：实测有网络下清华 `pypi.tuna` 返回 `from versions: none`（等于查不到包），换阿里云 `mirrors.aliyun.com/pypi/simple` 立刻正常。装库失败先换源再怀疑包名，别对同一个镜像反复重试。
- 大批量库安装出现在任务现场＝规划失误：提前把依赖矩阵②整包装进 `DOC_WORK_LIBS` 目录（配方见上），大下载不再出现在任务现场。

## PPT 工具链（选择，不是必装）
- **必用**：python-pptx（读写结构）；判溢出/越界走演示类 COM——PowerPoint 或 WPS 演示（KWPP，同一适配层，`TextFrame2.TextRange.BoundHeight` 两侧都有；仅 Windows）；渲图走通道②③（pptx→pdf→png）。
- **可选**：pptx-automizer（Node 库，克隆模板样页、替换文本/表/图/图表）——需自备 Node 并自行安装（见 README 依赖矩阵），不用它也能靠 python-pptx ＋ COM 完成全部任务。借用前先看它自带的 AI 用法说明（如 `AI-INSTRUCTOR.md`），比转述准。
- **不要装**：`pptx-template`（PyPI，钉死旧版 python-pptx、老 pandas，与 1.x 直接冲突）；Marp/Slidev（产物是 HTML/PDF，不是原生 pptx）。

## 字体自查（影响版式与 PPT 行高）
- **怎么查本机有什么字体（Windows，注册表探针）**：
  ```powershell
  @('HKLM:','HKCU:') | ForEach-Object { $k = $_ + '\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts'
    (Get-ItemProperty $k -EA SilentlyContinue).PSObject.Properties |
      Where-Object { $_.Name -notmatch '^PS' } | ForEach-Object { $_.Name } } | Sort-Object -Unique
  # 坑：注册表里中文字体存的是**英文族名**（SimSun、SimHei…），用中文名 grep 会得到「全部缺失」的假结论。
  # 坑：别写成 'Registry::HKEY_' + $_ —— 会拼出 HKEY_HKLM / HKEY_HKCU，键不存在、Get-ItemProperty 静默返回空，于是永远「无输出」（假阴性）。
  # 非 Windows 用现成命令：Linux `fc-list :lang=zh family`；macOS `system_profiler SPFontsDataType | grep -i -A1 'family'`。
  ```
- **常见基线**：Windows 一般自带 SimSun（宋体）/ NSimSun / SimHei（黑体）/ FangSong（仿宋）/ KaiTi（楷体）/ Microsoft YaHei（雅黑）/ DengXian（等线）＋ Times New Roman / Consolas；中文扩展包（华文系列等）是否齐全因机器而异，以上面探针为准。
- **学校/机关模板常点名 `仿宋_GB2312`、`楷体_GB2312`，现代系统多半没有**：缺时渲染会按替代字体走（宽度/行高有差）。**缺不缺都改流程**：模板写该族名而本机没有 → 按替代字体出图，并在交付说明写清「模板要求 X，本机以 Y 渲染」，不当缺陷报、别把预览差当 bug。
- **用户级装字体（免管理员）**：把 `.ttf/.ttc` 拷进 `%LOCALAPPDATA%\Microsoft\Windows\Fonts` → 在 HKCU 的 `Software\Microsoft\Windows NT\CurrentVersion\Fonts` 加一条 `"族名 (TrueType)" = 文件名` → **重启 Word**（列表没出现就注销一次；`Restart-Service FontCache` 需提权）。能不能用，以探针输出＋Word 字体下拉实测为准。
- **字体文件不在盘上时，任何工具都装不出来**：得先由用户提供字体文件（旧 Office/Win 机器或模板包自带），再按上面配方装。别承诺「自动补齐字体」。
- **GB2312 字符集局限**：只覆盖 6763 个常用汉字，没有扩展区（生僻字、部分人名地名、繁体异体）。正文别整体切到 GB2312 族，只在模板硬写该族名的地方用；正文继续用 SimSun/FangSong 这类带扩展区的字族。
- 换机器后**清单不会跟着走**：本机有什么字体是探针出来的，不是文档里抄的；结论若与本文不同，以探针为准。

## 路径与进程
- 含中日韩的路径喂**外部工具**前先 ASCII 化：复制到纯 ASCII 工作目录再跑，或用 `runpy.run_path` 的 ASCII launcher。脚本落盘仍写在工作区原位，副本只用于执行。**例外：LibreOffice Kit 实测直吃中文路径**（见上）。
- `workdir` 参数指向尚不存在的目录会报 `spawn … ENOENT`（看着像解释器没了，其实是 cwd 不存在）。先建目录再传 workdir。
- 外层包装已接管 stdout 时别再包一层：`ValueError: I/O operation on closed file`。报告写文件，不 print。
- 任务中间产物别写死目录名：落到 `<任务目录>`（可设 `DOC_WORK_TMP` 统一指过去），交付后清理。
- python-docx 写不了 .doc（那是二进制格式）；要 .doc 只能走 Office COM 的 `SaveAs2`（Word 与 WPS 文字实测都行，见上「Office COM：微软 Office 与 WPS」节）。
- 宿主文件沙箱通常限制在工作区之内，越界写会报 `EPERM`。要纯 ASCII 路径就在**工作区内**建 ASCII 子目录，别往盘根写。
- 子进程打中文、父进程按 utf-8 硬解可能抛 `UnicodeDecodeError`（Windows 控制台默认 GBK）。拿 bytes 自己试 utf-8 再退 gbk，并给子进程塞 `PYTHONIOENCODING=utf-8`。

## OOXML 两条硬规则
- `w:pPr` 子元素有定序：`w:spacing` 必须在 `w:ind` / `w:jc` / `w:outlineLvl` 之前，乱序 Word 打开会异常或不生效。
- 标题段必须带 `w:outlineLvl`，否则 Word 里更新目录域得到空目录、导出的 PDF 没有书签。
- python-docx 的高层属性读不了新版 Word 写的字面量（`jc="start"` 会抛 `WD_PARAGRAPH_ALIGNMENT has no XML mapping`）。核验一律读原始 XML 属性，不读高级属性。

## 库能力边界（别凭印象，用前先跑一次自证）
- **PDF 作为输入**：装了 `pypdf` / `pdfplumber` / `pymupdf` / `reportlab` 后可做：逐页抽文本、内嵌图抽取（`page.images`）、元数据、合并（1+1=2 页）、拆分（单页抽出）、旋转（回读 `/Rotate=90`）。`pdf_probe.py` 里 pypdf 读不动（坏 xref/非标导出件）会自动降级 pymupdf 重跑并打 `ENGINE=fitz(fallback)`。**做不到**：表单填充、加密/解密。OCR 走 `docwk.py ocr`（rapidocr 离线可用，模型随包零下载）。
- **pdf2docx**：保版式转 docx 的量级参考约 1 页/秒（示例值，按你的机器实测为准）；版式复刻判据见 `formats/pdf.md`「执行 B」。现成的两条替代路不变：① Word COM 重排取正文/表格（慢，且版式≠原件）；② 渲图/解书签 → 通道②③ render ＋ `toc_from_pdf.py`。
- **OCR（首选 rapidocr）**：`docwk.py ocr 扫描件.pdf -o 目录`——量级参考约 10s/页（含初始化，示例值）；中文打印体行级可与页图肉眼对账；**保证范围＝文本级**（行序是检出序，拼版跨栏混排），版面重建/手写/印章不在内。备选：`tesseract` 常在 PATH 之外；Windows 自带 OCR 引擎可用——`powershell.exe`（5.1）加载 `[Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]` 成功，可识别语言看 `AvailableRecognizerLanguages`；**pwsh 7 直接加载该 WinRT 类型会失败，必须走 5.1**。
- **docx 批注可写**：python-docx 1.2+ 有 `doc.comments.add_comment(runs, text, author, initials)`，锚的是 **Run 或 Run 序列，不是 Paragraph**（拿 Paragraph 试会 `TypeError: 'Paragraph' object is not subscriptable`）。
- **docx 不能新建图表**：`Document.add_chart` 不存在；xlsx 侧 `openpyxl.chart.BarChart`、pptx 侧 `add_chart` 可用。Word 里要图表只能贴图片。
- **修订痕迹（`w:ins`/`w:del`）库无 API**：只能读原始 XML；写入要手写标记，Word 打开有风险，默认不做。
- **加密 Office 文件**：python-docx / openpyxl / python-pptx 都不收密码；要开只能走 Word/Excel COM 的 `Open(PasswordDocument:=…)`（**未验证过的机器别写成已验证**，先拿一个自加密样本试）。
- 实测与本文冲突时，以**你自己跑出来的探针输出**为准，并把差异记进任务档案。
