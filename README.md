# doc-work · 办公文档作业技能

> A production-shaped **Agent Skill** for getting real work done with `.docx` / `.pptx` / `.xlsx` / `.pdf` — templates, formatting, bulk edits, and honest verification.
> 面向 AI agent 的办公文档作业技能：套模板排版、批量改稿、格式核验、转换交付，附带一套「不许假绿」的自证脚本。

> **平台与依赖面（装前必读）**：版式真值（页码、渲染）与 Excel 公式重算走本机 **Office COM——Windows 且装了 Microsoft Office 或 WPS 任一套件即可**（2026-12-16 双套件实测；WPS 侧另有免 COM 的 `kwpsconvert` 转换通道）。两侧不等价，差异（ProgID／进程名／静默方式／僵尸判据）收在 `scripts/office_suite.ps1` 一次判完，**判族只认 CLSID 全长、可用性必须真起一次**。其它环境自动降级到 LibreOffice Kit / 系统通道，`render` 永远打印 `CHANNEL=`（`word` / `wps` / `kit` / `lo`）告诉你走的哪条，但**降级通道的版式与页码不保证**（实测同一份稿两通道就差过一页）；`CHANNEL=wps` 是真值通道之一、口径按 WPS，交付说明要写明与 Word 可能有分页差。只读内容、批量改文字、格式核验不依赖 Office。缺库先 `docwk.py doctor` 自查，再 `docwk.py setup` 一键补。

它不是「怎么用 python-docx」的教程，而是**把文档作业做成可复核的流水线**：
定标 → 备料 → 执行 → 收口，每段有对应的探测脚本与判据，产物必须能自证「我扫到了什么、我认不出什么、PASS 还是 FAIL」。

## In short (English)

**doc-work** is an [Agent Skill](https://docs.claude.com/en/docs/agents-and-tools/agent-skills/overview) for doing real document work with `.docx` / `.pptx` / `.xlsx` / `.pdf`: filling templates, reformatting, bulk edits, conversion, and — the part most tooling skips — **verifying the deliverable actually came out right**.

The failure mode it targets is the *silent false green*: every check passes and the file is still wrong (TOC page numbers off by one, a renderer that "succeeded" but produced fewer images than pages, OOXML child-element order that Word reinterprets, stale Excel formula caches, a scanned PDF converted into an empty shell). Those are turned into executable assertions in `scripts/`, not reminders in prose.

```bash
pip install -r requirements.txt
python scripts/docwk.py doctor     # which render/convert channel this machine has
python scripts/docwk.py selftest   # proves the assertions actually bite
python scripts/docwk.py regress --full
```

Drop the repo into your agent's skills directory (the repo root **is** the skill root: `SKILL.md` + `references/` + `templates/` + `scripts/`). Rendering/verification channels degrade automatically: Office COM — Microsoft Office *or* WPS on Windows (measured together on one machine, 2026-12-16) → LibreOffice Kit → system LibreOffice + PyMuPDF rasterization; the active channel is always printed as `CHANNEL=` (`word` / `wps` / `kit` / `lo`) so degraded output is never silently treated as authoritative. Page counts and layout verdicts trust whichever Office COM suite actually answered (`word` or `wps`), and a `wps` verdict must be disclosed as WPS-metric in the delivery note. Suite detection never trusts `app.Name`/`app.Build` — WPS reports Microsoft's names — it compares full CLSIDs and requires a real activation.

Notes: skill prose is Chinese (the trigger phrases, pitfall names and verdict labels are what the assertions grep for), scripts require Python 3.10+, and `regress` SKIPs cells whose capability is missing instead of failing — see [CONTRIBUTING.md](CONTRIBUTING.md). MIT licensed.

---

## 为什么需要它

办公文档最容易出的不是报错，而是**静默假绿**：所有检查都过了，交付件仍是错的。
常见形态（每条在 `references/pitfalls.md` 里都有对应探针）：

- 目录页码回填用了转换器的页数，和 Word 实际分页差 1 页，看起来一切正常；
- 渲染脚本「成功」退出，但只出了 2 张图，要的是 3 页；
- 手写 OOXML 的子元素顺序不合规，声明层全绿，Word 打开后线宽/加粗莫名丢失；
- Excel 公式缓存是旧值，读出来是对的，用户打开一重算就崩；
- 扫描件 PDF 被当成文本层文档硬转，得到一个空壳 docx。

本技能把这些变成**脚本里的断言**，而不是文档里的叮嘱。

## 30 秒上手

```bash
git clone <你的仓库地址> doc-work   # 直连不通见下方「取源」
cd doc-work
pip install -r requirements.txt          # 核心六包（含 render 要用的 pymupdf）；PDF 扩展档见依赖矩阵
python scripts/docwk.py setup            # 或一键：先探现成库，缺才装（阿里→清华→PyPI 回退）
python scripts/docwk.py doctor           # 打印这台机器能用哪条渲染/转换通道
python scripts/docwk.py selftest         # 不碰任何真实文件，验证断言真的会咬人
```

`doctor` 的输出就是你后续所有判断的前提——它当场告诉你这轮走哪套 Office COM（微软或 WPS）还是降级通道：

```
WORD_COM = ok 16.0（render / word-measure 的版式与页码靠它；走的是微软 Word 一侧）
OFFICE   = 微软侧 Word.Application, Excel.Application, PowerPoint.Application | WPS 侧 无
WPSCLI   = missing（装了 WPS 即有免 COM 的 kwpsconvert 转换通道）
KIT      = missing（DSH 自带；非 DSH 环境可忽略）
SOFFICE  = missing（装 LibreOffice 即有通用渲染/导出通道）
PYLIBS   = 用解释器 site-packages
PDFLIBS  = pymupdf, pdf2docx, pypdf, rapidocr
建议通道 = Word（版式/页码以它为准）
```

> 上面这台只装了微软 Office。两套都装（或只装 WPS）时 `OFFICE` 行会把 WPS 侧的 ProgID 一并列出、`WPSCLI` 行给出 kwpsconvert 入口，建议通道随之写成「WPS 文字（版式按 WPS 口径）」——**纯 WPS 机器同样有 COM 通道，不该判成「没装 Office、只能降级」**。

给 agent 用：把整个目录放到宿主的 skills 目录下（见[安装](#安装)），让它自己读 `SKILL.md`。

## 安装

仓库根就是 skill 根——`SKILL.md` 加它引用的 `references/`、`templates/`、`scripts/` 是一个整体，别拆开。

| 宿主 | 怎么装 |
|---|---|
| Claude Code 等支持 Agent Skills 的宿主 | 把仓库放到技能目录（如 `~/.claude/skills/doc-work/`），保留目录名 |
| DeepSeek Harness | 整仓放到 `~/.dsh/skills/doc-work/`（目录包形式：免改配置、免重启，宿主 watcher 当场生效）；或把仓库路径写进 `customSkillDirs`（需改配置并重启才可见） |
| 其它 agent / 纯人工 | 把 `SKILL.md` 当 README 的路由表用，脚本可独立调用 |

Windows 上若 `python` 不在 PATH（直接敲会弹 Microsoft Store），用启动器：

```powershell
pwsh -File scripts/docwk.ps1 doctor     # 没装 pwsh 7 就换 powershell：脚本一律 UTF-8 + BOM，5.1 也能读
```

**取源（直连不通时）**：整仓走镜像 zip，落地后必须逐文件校验数量与字节数——镜像最怕缺文件而不报错：

```powershell
Invoke-WebRequest https://gh-proxy.com/https://github.com/<owner>/doc-work/archive/refs/heads/main.zip -OutFile main.zip
Expand-Archive main.zip -DestinationPath .
# 权威清单：https://data.jsdelivr.com/v1/packages/gh/<owner>/doc-work@main 比对文件数与字节数，缺/差/多三项为空再继续
```

## 目录结构

```
doc-work/
├── SKILL.md              技能本体：边界、资源路由表、四段三相、铁律、脚本索引
├── references/           按阶段加载的经验文档（不整篇读，按路由表查）
│   ├── environment.md    定标段：环境自查、通道矩阵、依赖矩阵
│   ├── cheatsheet.md     执行段：按格式查可用代码写法
│   ├── verify.md         收口段：断言清单与判据
│   ├── pitfalls.md       事后查：静默假绿与禁区，每条带探针
│   ├── spec-sheet.md     规格表怎么量
│   ├── dossier.md        任务档案该记什么
│   └── formats/          word / pptx / xlsx / pdf 四份格式附件
├── templates/            套模板开工用的规格与内容包骨架
├── scripts/              总入口 docwk.py ＋ 探针脚本（清单见 SKILL.md 脚本索引）
├── fixtures/             名册回归用的合成样本（全部合成，无真实信息）
└── tools/                样本生成器等维护用脚本
```

## 依赖矩阵

| 能力 | 必需性 | 说明 |
|---|---|---|
| Python 3.10+ | **必需** | 所有脚本；同机有多套解释器（PATH 一套、宿主捆绑一套）时两边都要装齐，或用 `DOC_WORK_PYTHON` 固定一套 |
| python-docx / openpyxl / python-pptx / lxml / Pillow / pymupdf | **必需（核心档）** | 读写 Office 三件套 + 光栅化，`requirements.txt` 已列；DSH 捆绑解释器自带前五件，只差 pymupdf——`docwk.py setup --core` 一键补 |
| Microsoft Word / Excel / PowerPoint（仅 Windows） | 推荐（与 WPS 二选一即可） | 版式真值通道：页数、分页、溢出量测、导出。**页码以实际命中的那套 Office COM 为准**（`CHANNEL=word`） |
| WPS Office（仅 Windows；2026-12-16 实测版本 12.1.0.30321） | 推荐（与 Microsoft Office 二选一即可） | 并列的版式真值通道：`KWPS/KET/KWPP.Application` 三件套实测可用（导 PDF、`ComputeStatistics`、`CalculateFullRebuild`、`BoundHeight`），另带**免 COM** 的 `kwpsconvert` 命令行转换器（入口 `docwk.py wps-convert`）。走它时 `render` 打 `CHANNEL=wps`，按 WPS 口径交付说明要写明；个人版/专业版差异未验 |
| LibreOffice（`soffice`） | 推荐 | 两侧 Office COM 都没有时的通用通道：转 PDF、导出、渲染 |
| pymupdf | **必需（核心档，v0.1.4 起）** | Word 只导出 PDF，**PDF→PNG 这一步**靠 Kit 或它；缺它 render 出不了图（12-15 外部验收缺陷 C 的教训，已从按需档提上来） |
| pdf2docx | 扩展档 | 「先转 docx 再改」路线依赖它；`docwk.py setup` 或 `requirements-pdf.txt` |
| pypdf / pdfplumber | 扩展档 | 常规 PDF 读取与表格抽取 |
| rapidocr（旧包名 rapidocr-onnxruntime 也兼容） | 扩展档 | 扫描件 OCR 需要；只承诺文本级抽取，版面重建/手写/印章属超范围；两个包名 import 路径不同，脚本会自动回退 |
| reportlab / docxtpl | 扩展档 | 生成 PDF / 模板填充 |
| DSH LibreOffice Kit | 可选 | DSH 桌面端自带；非 DSH 环境忽略该行 |
| Node + pptx-automizer | 可选 | 克隆模板样页；没有它也能靠 python-pptx + COM 完成 |

三个「不用装」的提醒：

- **没有 pandoc 也很正常**，本技能不依赖它，抽文本走 python-docx / pdf_probe / openpyxl；
- 缺库的报错常常是**路径没加**而不是没装——先 `python -c "import pymupdf"` 确认；
- 别装 `pptx-template`（钉死旧版 python-pptx，会与 1.x 冲突）。

## 环境变量

全部可选，不设也能跑（脚本会自己找）：

| 变量 | 作用 |
|---|---|
| `DOC_WORK_PYTHON` | 启动器用的解释器路径 |
| `DOC_WORK_LIBS` | 存放 pymupdf/pdf2docx/rapidocr 等扩展库的目录 |
| `DOC_WORK_SOFFICE` | LibreOffice 主程序路径 |
| `DOC_WORK_KIT_CLI` | DSH LibreOffice Kit 的 `cli.js` 路径 |
| `DOC_WORK_NODE` | 跑 Kit 用的 node |
| `DOC_WORK_FIXTURES` / `DOC_WORK_TMP` | 名册样本目录 / 中间产物目录 |
| `DOC_WORK_SUITE` | `ms` 或 `wps`：整族切 Office 侧（不设＝微软优先、缺则退 WPS） |
| `DOC_WORK_OFFICE_APP` | 钉到具体 ProgID（如 `KWPS.Application`）；归属仍按 CLSID 判 |
| `DOC_WORK_WPSCLI` | 指到 WPS 自带的 `kwpsconvert.exe`（免 COM 转换通道的入口） |

## 总入口：`docwk.py`

路由表让 agent 自己拼脚本顺序与参数，历史上最常见的浪费是参数顺序错、JSON 中转、以及「渲染通了但没出图还以为成了」。
所以顺序、参数、退出码、通道降级全部固化在一个入口里：

| 子命令 | 干什么 |
|---|---|
| `doctor` | 开局先测这台机器能用哪条通道 |
| `quick IN.pdf OUT.docx` / `quick IN.docx` | 轻档一键：判型→转换/探型→抽验，3 行收口 |
| `spec IN.docx -o spec.json` | 量规格（含版心宽、表宽溢出、缩进异常、未识别计数） |
| `check IN.docx [--expect spec.json]` | 一条命令打完全部不变式 |
| `render IN.docx --out 目录 --pages 1,2` | Office COM 优先（微软 Word → WPS 文字），都不可用才自动降级；打印 `CHANNEL=word\|wps\|kit\|lo` |
| `wps-convert IN [--to pdf\|docx\|xlsx\|pptx\|photo] [-o OUT]` | WPS 侧转换通道：`kwpsconvert` 命令行优先（免 COM），缺则退 COM 另存；打 `CHANNEL=wps-cli\|wps-com` |
| `fill IN.docx PACKS.json OUT.docx --packs --dry-run` | 按变更包逐段替换（先 dry-run） |
| `normalize IN.docx [-o OUT.docx] [--check]` | 查/修 OOXML 子元素定序：缺省即修，`--check` 只查 |
| `toc-from-pdf X.pdf pages.json` / `toc-patch 草稿.docx pages.json 成品.docx` | 目录页码取与回填 |
| `pdf` / `pdf-render` / `ocr` / `pdf2docx` / `images` | PDF 三件套探测 / 出整页图（断言图数＝页数）/ 扫描件 OCR / 保格式改内容第一步 / 抽图与图注对照 |
| `pptx-spec` / `pptx-fill` / `pptx-check` / `pptx-render` | PPT 盘版式 → 按版式填 → 断言（溢出用 COM 量，不渲图）→ 只渲被点名页 |
| `xlsx-spec` / `xlsx-check` / `xlsx-recalc` | Excel 盘表 → 断言 → 用 COM 真重算一遍另存 |
| `selftest` / `lint` / `regress` | 自检断言会咬人 / 技能自身守门 / 名册回归 |
| `setup [--core\|--pdf]` | 一键补依赖：核心六包 / PDF 扩展六库（探针先验现成库，齐即跳过下载） |
| `sweep [--yes]` | 插件卸载后的清场：dry-run 列材料化副本/心跳/缓存三处，`--yes` 只删戳认主的目录（宿主停用/卸载链实测不回调插件析构，清理靠自己跑这条） |

每个子命令都支持 `--help`。

**退出码约定**（全仓统一，agent 靠它决策，不靠读日志猜）：

| 码 | 含义 |
|---|---|
| 0 | 通过 |
| 1 | 断言失败（有 FAIL） |
| 2 | 用法或输入错误 |
| 3 | 渲染没出够图 / 缺库 |
| 4 | COM 与降级通道都不可用 |
| 5 | 判型为扫描件，超出轻档范围 |

## 核心约定

- **自证契约**：每个探测/核验脚本必须打印「扫到了什么（计数）／认不出的（unrecognized）／PASS 或 FAIL」，
  未识别非 0 或 FAIL 就退出非 0；渲染类脚本必须断言**图数 = 要的页数**。
- **声明层全绿 ≠ 对**：凡结论涉及线、缩进、表宽、折行、打印效果，必须有一条渲图或结构数值判据兜底。
- **只走副本**：原件只读，改前备份，交付用新名。
- **不许代填**：封面日期、签名等事实性空缺留空，列成待填清单交回用户。
- **既有文件的惯例压倒本技能**：编辑模板先摸清它自己的约定，照它来。

详见 `SKILL.md`（§3 自证契约、§6 铁律）。


## 测试

```bash
python scripts/docwk.py selftest              # 合成样本，验证断言真会咬人
python scripts/docwk.py regress --full        # 名册回归：历史翻车样本 × 判据矩阵
python tools/make_fixtures.py                 # 重新生成 fixtures/ 里的合成样本
```

`regress` 允许 SKIP：某格依赖某一侧 Office COM（微软或 WPS）或某个库，本机没有就跳过并说明原因，不判红——
换台机器跑出名册不该满屏假红。加 `--strict` 可把 SKIP 也算失败（CI 用）。

## 已知边界与诚实声明

- **版式真值通道是本机 Office COM（仅 Windows）：Microsoft Word 或 WPS 文字**，2026-12-16 一台同装两套的机器实测
  三个样本的页数/字数/字符数逐项一致，复杂中文文档（域、自动目录、题注、文本框、竖排）的分页差**未验**。
  走哪侧由 `CHANNEL=word`／`CHANNEL=wps` 报出；macOS/Linux 走 LibreOffice 时，分页、线宽、行高与 Word 有差异。
  本技能要求把「用了哪条通道」写进交付说明，但差异本身无法消除。
- LibreOffice 直渲 `.docx` **不作为版式判据**（会给无边框表格补灰线、丢细线）；
  正确顺序是 Office COM（Word 或 WPS 文字）导出 PDF，再把 PDF 光栅化。
- 扫描件 OCR 只承诺**文本级**抽取（读内容、检索、关键词对账），行序是引擎检出序而非版面序；
  版面重建、手写、印章、PDF 表单填充、加密 PDF 属超范围，脚本会直判退 5 而不是硬试。
- `regress` 名册与文档中的数值判据在 Windows ＋ 同装 Microsoft Office 与 WPS 两套的机器上开发验证（2026-12-16）；
  **只装 WPS 的机器没验过**（两套都装的机器验不出 `Word.Application` 会不会被 WPS 顶替——判族按 CLSID 全长兜底），
  非 Windows 环境下依赖 LibreOffice 的格子同样请视其为「待你验证」，跑不通欢迎开 issue 附输出。
- 技能文档正文为中文（触发判据、坑名、判据用语在长期实践中已固化），脚本输出亦为中文标签 + 结构化字段。

## 贡献

新经验怎么进这个仓库，有一套准入判据（四条全满足才收，默认动作是不写）；
改脚本必须附名册输出。见 [CONTRIBUTING.md](CONTRIBUTING.md)。

## 许可

[MIT](LICENSE)。
