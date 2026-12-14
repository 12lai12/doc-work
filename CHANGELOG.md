# 更新记录

遵循 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/) 与语义化版本。

## 未发布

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
