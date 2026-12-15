# 更新记录

遵循 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/) 与语义化版本。

## 未发布

## v0.1.6 - 2026-12-15

### 修复

- **`docwk.py lint` 吞参数**：`cmd_lint` 构造子进程时不带 `argv`，`--skill/--scripts/--private` 全部丢失——「文档与脚本分两处」的布局（自用副本即此形态）跑 lint 直接 `FileNotFoundError: ...\scripts\SKILL.md`，只能绕过总入口裸调 `skill_lint.py`。现原样透传，usage 行同步标注参数。实测修后自用侧 `lint --skill … --scripts … --private` rc=0。

## v0.1.5 - 2026-12-15

按第三份外部评测报告（实机全流程＋A/B 对照，综合 4/5 推荐安装）修包装层三条。本轮**不动任何判据本体**：报告 5 项里问题 2（未上架）属目录侧年龄门，问题 5（依赖面标注）属文案，均不涉及代码行为。

### 修复

- **技能树不再长字节码（报告问题 3，根因比报告更深一层）**：报告观察到「任何脚本 import 即在技能 scripts 目录生成 .pyc，测后仍在」。修的时候查出**主犯是本技能自己的守门**——`skill_lint.py` 判据 3c 用 `py_compile.compile()` 逐个语法自检，该 API 无视 `PYTHONDONTWRITEBYTECODE` 与 `sys.dont_write_bytecode`，跑一次 lint 就在 `scripts/__pycache__` 落一整套 .pyc（本机实测 22 个）。现：3c 改 `compile(src, f, 'exec')` 内存编译（同样抓得住半截文件，自证行加 `内存编译=N` 计数）；`docwk.ps1` 置 `$env:PYTHONDONTWRITEBYTECODE`、`docwk.py` 同置 `sys.dont_write_bytecode` 与 `os.environ[...]`（后者为让 `run_capture` 派生的子脚本进程一并继承，只挡入口则子进程照污染）。
- **退三与降级文案改指一条命令（报告问题 4）**：`ocr_doc.py` 两处缺库文案、`fixtures/README.md` 的装配方指引原先都指向 `references/environment.md` 让人自己找配方，现直接给 `python scripts/docwk.py setup`（配方文档降为括号内的第二落点）。`doctor` 的 `PDFLIBS=none` 行 v0.1.4 已给一键命令，本轮补齐其余落点。
- **新增守门两处（把上面两条变成防回潮断言）**：`skill_lint.py` 判据 10「字节码卫生」（技能树内不许残留 `__pycache__`/`.pyc`，`--private` 照查；扫描排除不随包的 `tools/` 与样本/中间产物目录）；名册新格 `pycache-hygiene`（`tier=quick`，走执行器新增的 `pyliteral` 步型绕过启动器直跑 `docwk.py selftest`，步后由新增的 `no_pycache` 断言扫树）。**咬合测试已做**：临时把 `sys.dont_write_bytecode` 改 False，该格即报 `RED … 步骤1 跑完技能树长出字节码: scripts` 退 1，还原后回绿。

## v0.1.4 - 2026-12-15

按第二份外部验收日志（18 命令台账＋7 项问题清单）落实。收下两个 P1 静默假绿、依赖分档错位与打包卫生；「装完插件还要自己找东西装」的观感从机制上解决。

### 修复

- **`xlsx-recalc` 相对输出路径不再写错地方（验收缺陷 A，P1）**：相对 `$Out` 交给 Excel COM 后由它按自身工作目录（Office 默认「文档」）解析，产物不在目标位置却报 `RECALCED`——缓存判据建立在不存在的前提上。现先归一绝对路径（`docwk.py` 入口同做，双保险）、自动建父目录，报 `ok` 前断言落点，不成立打 `saveas-miss` 退 4。
- **「缓存时效」探针真正跑起来了（验收缺陷 B，P1）**：`xlsx_recalc.ps1` 的 `GHOST_CLEAN` 诊断原与 JSON 契约同行 stdout，`xlsx_check.py` 整段 `json.loads` 必抛、恒 WARN「调用失败」——缓存过期判据从未生效。现诊断走 stderr，消费端只取首个 `{` 行并加产物存在断言；`xlsx_check.py` 调外壳改 `pwsh → powershell` 回退（只有 5.1 的机器此前同样恒缺这条探针）。
- **解释器发现链改捆绑 runtime 优先**：旧序 PATH 在前，先命中裸的系统 Python，造成「插件装完还要补依赖」错觉——宿主捆绑解释器本已自带 python-docx/openpyxl/python-pptx/lxml/Pillow。`docwk.ps1` 与收编后的 `setup_pdf.ps1` 统一为 `DOC_WORK_PYTHON → 宿主捆绑 → PATH`；SKILL.md §1 早已写着这个顺序，本次代码对齐文档。
- **`setup_pdf.ps1` 的 `--size` 复核修好**：`--size` 原被写进 `Join-Path` 当路径片段——该行在真实安装路径上（DryRun 之后），此前从没执行过。改独立参数传入。

### 新增

- **`docwk.py setup` 一键补依赖**：`--core` 补核心六包、默认补 PDF 扩展六库；转调 `scripts/setup_pdf.ps1`（`setup_probe.py` 先探现成库，齐即跳过下载；镜像按 阿里→清华→默认 PyPI 回退；`-Packages` 可显式覆盖）。
- **setup_pdf.ps1 / setup_probe.py 收编入技能仓并登记索引**：两脚本此前只存在于 npm 插件 overlay，SKILL.md 无索引、probe 无失败退路——外部副本 lint 3 红（验收缺陷 E）即此。现入仓统一守门；probe 输出 `HAVE/MISSING` 计数、缺库退 3（自证契约）。
- **依赖两档拆分**：`requirements.txt`＝核心档（三件套读写＋pymupdf——它是 render 光栅化当前唯一后端，验收缺陷 C 证明放按需档会让新机器首跑零图退 3）；`requirements-pdf.txt`＝扩展档（pypdf/pdf2docx/pdfplumber/reportlab/docxtpl/rapidocr）。`skill_lint.py` 判据 8 改读两档并集；`doctor` 的 `PDFLIBS=none` 文案点明 render 依赖并指一键补。
- **名册两格（非像素判据，验收缺陷 A/B 各一格）**：`recalc-relative-out`（裸 `pwsh -File xlsx_recalc.ps1` 传相对 OUT，产物必须落调用目录——专咬 ps1 自身的归一路径，不被入口兜底掩盖）与 `recalc-cached-probe`（`xlsx-check` 必须出「缓存与重算一致」断言行且无「调用失败」——探针失效的回归网）。样本 `sample-formulas.xlsx` 由 `make_fixtures.py` 经真 Excel 重算产出（openpyxl 写不了缓存值；无 Excel 机器上该样本缺席、两格按缺样本 SKIP）；`regress` 新增步骤级 `cwd` 支持。

### 文档

- README「30 秒上手」「依赖矩阵」「子命令表」、environment.md 依赖矩阵、formats/pdf.md「库从哪来」同步两档口径与一键补依赖路径。
- 安装副本名册 SKIP 文案改指「样本由上游随包分发」，不再指向插件不含的 `tools/make_fixtures.py`（验收缺陷 D 的口径面；样本随包问题在封装层处理）。

## v0.1.3 - 2026-12-14

### 修复

- **`docwk.ps1` 在 Windows PowerShell 5.1 下假报 `NO_PYTHON`**：解释器验活片段把 python 代码包在 PS 单引号串里、内层用双引号——5.1 向原生进程传参时会切坏内层双引号，python 收到残缺代码报 SyntaxError，脚本把「报错」误判成「该解释器不可执行」，候选全灭退 2；pwsh 7 两种写法都正常，故本机开发者难发现。用户机器默认恰恰是 5.1（外部部署记录里那句「python 找不到」高度同源）。修法：python 片段只用单引号、外层换 PS 双引号（两壳实测 `doctor` 皆 rc=0），并在原地留防回潮注释。全仓同类写法仅此一处（已扫）。

## v0.1.2 - 2026-12-14

### 修复

- **Office 脚本不再代你关文档**：4 个 COM 脚本（`word_measure` / `word_pagepng` / `pptx_measure` / `xlsx_recalc`）原先无条件 `Get-Process <APP> | Stop-Process -Force`——你正开着的 Word/PPT/Excel 文档会被连带强杀，未保存的内容直接丢。现改为只清理**没有主窗口**的残留实例（脚本崩了留下的僵尸），并打印 `GHOST_CLEAN=<进程> x<数量>`；有窗口的实例不动，改为依赖只读打开（`Documents.Open(..., $true)`）避开文件锁。

### 新增

- `skill_lint.py --private`：给自己机器上的**自用副本**跑判据用。跳过判据 7（发布卫生），并把判据 2b（项目个案词）降为 WARN——通用性约束只对发布出去的那份有意义，自用副本提自己的项目名与本机路径是正当的。

## v0.1.1 - 2026-12-14

按一份外部部署实测记录（另一台机器从零装一遍）复核后的修复版。那份记录的两个代码级问题在本仓库被逐行证实，另查出两处它没碰到的。

### 修复

- **OCR 依赖名对齐**：`ocr_doc.py` 只 import `rapidocr`，而 `requirements.txt` 声明的是旧包名 `rapidocr-onnxruntime`——照清单装完，名册 `ocr-golden` 必红。现在两个包名都试（新包优先），返回形状差异由 `_ocr_texts()` 抹平，`requirements.txt` 改声明 `rapidocr>=2.0`。
- **PowerShell 兼容**：5 个 `.ps1` 是无 BOM UTF-8 且含大量中文字面量，Windows 自带的 PowerShell 5.1 按 GBK 解码直接解析报错（实测单文件 6 处），只有 pwsh 7 侥幸能读。全部补 BOM 并统一 LF。
- **`-o`/`--out` 自动建目录**：`spec`/`pptx-spec`/`xlsx-spec`/`toc-from-pdf` 输出到不存在的路径会抛 `FileNotFoundError`（像脚本坏了），`render`/`pdf-render` 的 `--out` 同样不建目录。现在统一先建再写。
- **Kit 探测覆盖非系统盘**：候选路径原先只搜 `LOCALAPPDATA` / `PROGRAMFILES`，DSH 装在别的盘就认不出它自带的 Kit。现补各盘根一层探测，`DOC_WORK_KIT_CLI` 手工指路照旧。
- **Windows 启动器不再选中假 python**：`docwk.ps1` 原先 `Test-Path` 命中即用，而 Win11 的 `WindowsApps\python.exe` 是 0 字节应用执行别名——一跑就把系统设置/商店页面拉起来，任务本身没跑。现改为候选逐个 `-c` 验活并要求 >=3.10。
- **名册不再把环境抖动记成产品坏**：Word/COM 偶发 `80080005`（同一条 `regress --full` 首跑红、二跑绿）现于原步骤重试一次再判定，红项尾行截断从 80 字放宽到 240 字，便于直接定位。

### 新增

- `skill_lint.py` 两条发布判据：**8 依赖耦合**（脚本 import 的第三方模块名必须在 `requirements.txt` 有对应包名）、**9 外壳编码**（含非 ASCII 的 `.ps1` 必须带 UTF-8 BOM）。上一条能挡住本次这个 bug。

### 文档

- README 安装表补 DSH 的 `~/.dsh/skills/doc-work/` 目录包法（免改配置、免重启）；新增「取源」小节（镜像 zip + 逐文件字节校验）。
- `references/environment.md` 补：两套解释器＝两份依赖、`setx` 丢反斜杠改用 `SetEnvironmentVariable` + 正斜杠、镜像不通即换源（清华不通换阿里云）、Kit 手工指路一行；依赖表与 requirements 片段同步改名。
- CONTRIBUTING 补依赖名与 `.ps1` 编码两条准入口径。

## v0.1.0 - 2026-12-14

首次开源发布。

首次开源发布。

### 新增

- 总入口 `scripts/docwk.py`：`doctor` / `quick` / `spec` / `check` / `render` / `fill` / `normalize` /
  `toc-from-pdf` / `toc-patch` / `pdf` / `pdf-render` / `ocr` / `pdf2docx` / `images` / `pptx-*` / `xlsx-*` /
  `pdf-render` / `selftest` / `lint` / `regress`，统一退出码（0/1/2/3/4/5）。
- 渲染三级通道：Office COM → LibreOffice Kit → 系统 LibreOffice + PyMuPDF 光栅化，
  降级时打印 `CHANNEL=` 并要求写进交付说明。
- `scripts/pdf2png.py`：PDF→PNG 的唯一实现，Word 渲图链路在**没有 Kit** 的机器上改走它
  （只装 Word + PyMuPDF 即可出图），并新增 `docwk.py pdf-render` 子命令。
- `docwk.py doctor`：一条命令测出本机可用通道（WORD_COM / KIT / SOFFICE / PYLIBS / PDFLIBS / 建议通道）。
- 名册回归 `regress`：合成样本格 + `fixtures/` 边界样本；缺能力或缺样本自动 SKIP 并说明，`--strict` 可强制判红。
- `tools/make_fixtures.py`：可重复生成全部合成样本。
- 经验文档：`SKILL.md`（边界与资源路由、四段三相两把尺、自证契约、准入判据、格式路由、铁律、脚本索引）
  ＋ `references/`（环境自查、代码速查、核验清单、规格表、档案、翻车坑）＋ `references/formats/` 四份格式附件。
- 发布卫生检查并入 `docwk.py lint`：拦截本机路径、宿主专有目录、真实项目/人名。

### 变更（相对作者本机自用版）

- 解释器、Node、LibreOffice、PDF 扩展库、样本与临时目录全部改为环境变量 + 自动探测，不再有写死的安装路径；
- 工作区目录约定改为中性占位，由宿主自行替换；
- `python` 不在 PATH 时改用 `scripts/docwk.ps1` 启动器（候选顺序见文件头）。
