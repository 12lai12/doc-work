# 更新记录

遵循 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/) 与语义化版本。

## v0.1.14 - 2026-12-17

第 10 份外部评测（v0.1.14 包使用报告，附 128 文件原始证据包）F1–F6 收口版：六条行为级修复；
另经物化码核对确认第 9 份评测 D3（无 BOM UTF-16BE 书签）上轮漏修，一并补上；新增 `docwk.py sweep`
显式清场（第 11 份评测：宿主停用/卸载链不回调插件析构）。名册 30→33 格、样本 +5。

### 修复

- **`word-measure`/`pptx-measure` 别名带参即崩**（F2）：`_measure_pass` 写的是 `{...}[a] + [argv[i+1]]`——
  str+list，`--app/--keys/--pidfile` 任一都在 TypeError 上崩退 2。该别名是 v0.1.13 新增入口、名册 30 格
  无一格带参转调（与第八份「toc 链零覆盖」同构的发布盲区）。改为包一层列表；连带修复：`--keys 「一、,二、」`
  这类逗号串经 pwsh -File 绑定成单元素数组，usage 承诺的逗号形态此前从不命中——word_measure.ps1 内按逗号拆真。
  名册新增 full 档 `measure-alias-args`（真起 Word，PG= 行须逐键在场）。
- **`fill --packs` 三种静默假绿全咬**（F3）：未知 mode（如 replace）曾静默降级成 frag；frag 的空 old 是
  合法子串（空串恒在段内），会把新文本逐位插进每个字符之间、产物已废仍报「APPLY 改动 1 处」退 0；
  para 填成标题字符串曾抛裸 ValueError traceback。现未知 mode/frag 空 old/para 非数值逐条记 report 判红退 1、
  该 pack 不执行，负索引一并归「越界」。名册新增 quick 档 `fill-bad-mode`（三步三样本）。
- **`toc-patch` 全 miss 不再退 0**（F4）：标题与 `__PG__` 同一 run 时取不到标题，filled 0 missing 2 曾照旧
  落盘退 0——成品带 `__PG__` 静默出厂（第 8 份 B3 已见一例、当时只备注未判缺陷）。现全 miss 退 1、不写文件、
  提示「检查 run 拆分」；全文无 `__PG__` 时打 WARN 行。名册新增 quick 档 `toc-patch-missing`（样本 toc-samerun.docx）。
- **渲染腿中间 PDF 离开 %TEMP%**（F1）：`word_pagepng.ps1` 曾硬编码 `GetTempPath()`——装安全软件的机器上
  「Office 向自身 %TEMP% 导 PDF」必挂（九组对照 9/9 无一反例；Word 与 KWPS 同挂、普通文件写 TEMP 正常），
  render 恒卡在 T_REPAG 之后，版式判据整链不可用，满档名册第 12 格也断在这。改 `DOC_WORK_TMP\pagepng`，
  缺省落输出目录同级旁挂 `<out>._tmp`，并打 `EXPORT_TMP=` 契约行；catch/无光栅器/页全越界/成功四条退出路径
  收尾删中间产物。thesis-e2e 的 render 步补 `EXPORT_TMP=` 断言；pitfalls §18 记判据。
- **render 超时透出子进程 T_* 行**（F5）：超时消息曾让人「见上面 T_OPEN/T_REPAG 行」而入口超时分支从不
  转发子进程输出——评测方本轮只能手工复刻 .ps1 才定位到断点。现随退 4 打出 subprocess.run 超时回收到的部分输出，
  并写明 T_* 缺哪行就断在哪一步。
- **`setup` 开口先报影响面**（F6）：装包落点是当前解释器 site-packages（宿主捆绑解释器多会话共享），
  评测机一轮扩展档积累约 425MB 用户站零提示。现执行前打 NOTE 行，并给 `pip --target`＋`DOC_WORK_LIBS` 隔离路线；行为不变。
- **无 BOM 的 UTF-16BE 书签标题**（第 9 份评测 D3，物化码核对确认上轮未修）：`toc_from_pdf.py` 的 `decode_title`
  仅在字节头 FE FF 时转 UTF-16BE，WPS kwpsconvert 导出件的不带 BOM hex 中文标题整串 latin-1 乱码（页码仍对）。
  现偶长且「存在高字节 00 的对」或「≥1/3 低字节在拉丁可显区外」任一命中转 UTF-16BE；否则维持 latin-1
  （PDF 规范缺省，纯 ASCII 偶长标题不误伤）。

### 新增

- **`docwk.py sweep [--home D] [--cache D] [--yes]` 显式卸载清场**：第 11 份评测证实 DSH 0.3.0-rc.3 的停用/卸载
  链不会调用 apply 返回的析构——v0.1.14 宣称的「自动清场」在现宿主从不发生。sweep 缺省 dry-run 列三处
  （材料化副本/心跳/缓存）与归属判定，`--yes` 才删，且只删戳认主的目录（无戳/他人戳 KEEP 不动）；
  pip --user 库属共享资源不清。判定并入 selftest 四格（合成假树：dry 不删/他人戳留/无戳留/--yes 删认主三处）。
- 样本 +5：`fill-badmode/fill-emptyold/fill-badpara.json`、`toc-samerun.docx`（配 `toc-samerun-pages.json`）；
  make_fixtures 形态断言 39→41（含同 run 反形态回扫）。名册 30→**33 格**——三格全钉第 10 份报的真实翻车形态。

### 门数据（2026-12-17，本机＝Office 16＋WPS 12 双套件＋Kit）

门数据：`skill_lint` FAIL 0／WARN 0（ps1 8/8 带 BOM、SKILL 140 行、pitfalls 122 行）；`selftest` FAIL 0（20 项，含 sweep 归属判定 4 项）；
`make_fixtures --check` 形态断言 41 项 FAIL 0；终树 `regress --full --strict` **33 格绿 33／红 0／跳过 0**（本机双套件＋Kit 真跑），
新增三格（`measure-alias-args`／`fill-bad-mode`／`toc-patch-missing`）首跑全绿。`entry-interpreter` 此前两轮整册的假红
（外层多设 `DOC_WORK_LIBS` 让裸 venv 跳过重解，与上轮同因）在本轮基线口径（只设 `DOC_WORK_TMP`）整册下直接绿、无需补跑——坐实环境假红。
F2 手工复算链在场：`--keys 摘要,参考文献` 真起 Word、PG= 逐键行输出；F5 进程内探针触发超时、T_* 行随退 4 透出；F1 渲图后无中间 PDF 残留。

## v0.1.13 - 2026-12-16

第八份外部实测报告（0.1.13 包 / 本报告时点）修复版：三条 P1、三条 P2、七条 P3 全落行为层；
名册 26→30 格，把报告点名的两条盲区（toc 链零覆盖、Kit 腿从未被断言）钉成回归资产。

### 修复

- **`toc-from-pdf` 两条路全修**（P1-1）：`toc_from_pdf.py` 缺 `import os`——写文件前一行 `os.path.dirname`
  让成功路径必抛 NameError；无书签 PDF 对空候选列表 `max()` 抛 ValueError。另经本机复算抓出报告
  没走到的第三处：书签 dest 旧码只认 `/Dest`，而 Word/pymupdf 实际写 `/A(GoTo)`——即便前两条修完，
  页码也是整表 null 的「换姿势假绿」。现认四种 dest 形态；无书签退 3 打 `NO_OUTLINE`、页树读不出退 3
  打 `PDF_NO_PAGETREE`、页码全空退 3，全不产空表。文件头 docstring 的旧名 toc_parse.py 随改。
- **Kit 降级渲图链复活**（P1-2）：`render`/`pptx-render` 曾先 `makedirs(out)` 再把已存在目录交给
  kit `render --output-dir`，kit 自 mkdir 报 EEXIST、rc≠0，而入口只转写 stdout——用户见到的是
  「CHANNEL=kit + 空目录 + 退 3 + 零诊断」，且这正发生在无 Office 的机器上（降级链服务的对象）。
  改为渲进 `out/_kit` 一次性子目录、成功搬回再删；stderr 一律透出；CHANNEL 只在成功时打；
  降级通道同样按「图数=页数」收口（PNG=n/n 行）。SKILL §5 的手调规则随改为「仅直调 kit 时需要守」。
- **`wps-convert` 分列口径不再串标**（P1-3）：命中微软一侧时先 `WPS_CONVERT_WARN` 再照打
  `CHANNEL=wps-com`，自相矛盾；该行最易被抄进交付说明，Word 口径的版式真值会挂到 WPS 名下。
  现按 fam 打 `ms-com`／`wps-com`。
- **`wps-convert --to wps|et|dps` 经入口可达**（P2-1）：金山原生目标纳入 COM 另存映射
  （格式码 -1 按扩展名推断，名册 wps-native-roundtrip 的实测形态）；仅 WPS 侧 COM 认账，命中
  微软侧时如实报做不了。旧文案的「本机既没有 kwpsconvert」在 CLI 在场时是误导，改为报真实缺口
  与可选目标清单。
- **`fill` 形态错不再假绿/裸栈**（P2-2）：`--packs` 喂 token 映射表曾经 `data.get("packs", [])` 空转成
  「APPLY 改动 0 处 + OK」；现形态不符退 2 报「PACKS 形态不符」，packs 空表 WARN 出声，
  缺 `para` 键条目记 report「缺 para 键」并入 FAIL 判定退 1（此前在 `int(pk["para"])` 抛裸 KeyError）。
- **入口新增 `word-measure` / `pptx-measure` 别名**（P2-3）：转调同名 .ps1、自带 `-ExecutionPolicy Bypass`、
  `--app/--keys` 友好参数；此前用户照路由表手敲只能直调 ps1（Restricted 机器还会被策略拦）。
- **PAGE 域简写形态**（P3 中的判据项）：扫描面本就覆盖 word/ 全部部件，真正漏的是形态——旧正则只认
  `<w:instrText>`，`<w:fldSimple w:instr="PAGE">` 简写域整个不认（报告根因「没扫页眉页脚」经复算修正）。
  正则补 fldSimple 分支，NOTE 行注明扫描面与两种形态。
- **fitz FutureWarning 静音**（P3）：`import fitz` 旧别名的警告混进 stdout 会干扰按行取契约字段；
  入口侧本进程与全部子进程统一静音该条（只点名 fitz，不误伤别的警告）。
- **`doctor` 的 PDFLIBS 行点名缺库与连带后果**（P3）：对齐 requirements-pdf.txt 七件套，逐库给「缺了断哪条」。
- **`setup --help` 等子命令帮助回显自身用法行**（P3）：此前一律回全局帮助，看不出 setup 有 --core/--pdf。
- **`GHOST_HOLD` 一轮只打一次**（P3）：适配层 `Stop-OfficeGhost` 加 `-Quiet`，起进程前的预清理不出声。
- 封装仓侧两条（index.js 首启自检注释债、payload 口径双数）不在上游树，记封装仓 v0.1.14 节。

### 新增（名册与样本）

- 名册 26→**30 格**：`toc-from-pdf-both`（两条路契约行）、`render-kit-forced`（DOCWK_FORCE_KIT 真出图，
  caps 硬写 kit——旧格 `kit|pymupdf` 或条件让降级腿在任何装了 Office 的机器上都没被走到，这是两条 P1
  带病发布的机制根因）、`wps-channel-label`（两侧都钉一遍，串标即红）、`fill-bad-shape`（两种形态错，
  usage-contract 没管到的另一半）。
- `wps-cli-convert` 格补 `requires.caps=["wpscli"]`（0.1.13 加格时漏标，make_fixtures --check 本轮暴露）。
- 样本 +2：`bookmarked.pdf`（三级书签、/A(GoTo) dest 形态）、`fill-badshape.json`；make_fixtures 断言 35→39，
  并把样本真喂到被测脚本做行为级回扫；能力表同步 docwk._cap 的全名单（WPS 六名此前缺登记）。
- SKILL.md：退码读法附注（外层 `pwsh -Command` 末端接 `Out-String` 会把进程退码抹平，验令读 `$LASTEXITCODE`）；
  路由表目录回填行改指 `docwk.py word-measure`；docwk 子命令清单与 toc 链契约行随实现更新。

### 门数据（2026-12-16，本机＝同时装 Office 16 与 WPS 12）

- 改前基线：`regress --full --strict` 26 格（旧名册）绿 26 / 红 0 / 跳过 0，留档 `regress-before.log`。
- 改后：`make_fixtures --check` 39 项 FAIL 0；`skill_lint` FAIL 0 / WARN 0（含 SKILL 行数回压到预算内）；
  `selftest` FAIL 0；`regress --full --strict` **30 格绿 29 / 红 1 / 跳过 0**——那格 `entry-interpreter` 的红
  经复跑证实是**跑名册时外层多设了 `DOC_WORK_LIBS`**（裸 venv 因此跳过解释器重解），按基线同口径
  （只设 `DOC_WORK_TMP`、不设 `DOC_WORK_LIBS`）单格复跑 1/1 绿 312s，记为**测试方环境假红**，不改代码。
  即环境正确时 30/30 绿、0 跳过。新增四格（toc-from-pdf-both / render-kit-forced / wps-channel-label /
  fill-bad-shape）首跑全绿。两条 P1（toc 链、kit 渲图）此前正是「名册零覆盖」漏发，本轮补格后不回潮。

## v0.1.12 - 2026-12-16

WPS 适配版：WPS 从「判为不可用」升为正式通道；同时修掉两处会让发布物出假红/假绿的既有缺陷。

### 新增

- **`scripts/office_suite.ps1`（套件适配层）**：把微软 Office 与 WPS 在 ProgID／进程名／静默方式／
  僵尸判据四处的差异收在一处。归属判定只认 CLSID 全长（KWPS 与 Word 同为 `000209ff` 前缀，
  比前缀会漏）；判不出时一律按 WPS 的保守侧处理——误判方向不对称，把 WPS 当微软会让脚本
  按进程名收拾掉用户正在编辑的文档，反过来只是留几个僵尸进程。
- **WPS 成为 COM 正式通道**：`render` / `word-measure` / `xlsx-recalc` / `pptx-check` 四条线
  接入适配层，新增 `-App` 参数与 `SUITE=`／`GHOST_HOLD`／`NOTE_NOTQUIET` 诊断行；`CHANNEL=wps`
  与 `CHANNEL=word` 分列，口径不再混报。
- **`wps-convert` 子命令 + `scripts/wps_convert_com.ps1`**：WPS 自有格式 `.wps/.et/.dps` 与 OFD/CAJ
  的转换入口，双引擎——金山自带命令行（免 COM，沙箱禁跨进程 RPC 时仍能走通）与 COM 另存。
- **结构类判据**（`ooxml_normalize.py`）：`w:pPr` 必须是 `w:p` 的首个元素子节点（错了搬回并计数）；
  同名属性元素重复只报不删——删除类修复要等消费方引擎点名。
- 能力名册新增 `kwps` / `ket` / `kwpp` / `wpscli` / `wps` / `ms_word` / `ms_excel` / `ms_ppt`；
  环境变量 `DOC_WORK_SUITE=ms|wps` 整族切边，`DOC_WORK_OFFICE_APP=<ProgID>` 钉到具体入口。
- 名册新增 6 格 WPS 通道验证（命令行转换、.wps 往返、钉通道不许谎报、KWPS 量页、KET 重算、
  KWPP 量溢出），共 26 格。
- 守门件同步：`skill_lint` 判据 4（脚本须有计数输出／失败退出）跳过 dot-source 库 `office_suite.ps1`
  并写明理由——库被点引用，既不该往 stdout 印契约行，更不该 `exit`（那点退出会杀掉调用方脚本）；
  pitfalls 行数预算 90→130，理由写在判据注释里（本轮 6 条新坑均带实测日期与可跑探针，
  压行会把「按名误杀常驻实例」这类要命事实压掉），不是悄悄放宽。

### 修复

- **定序判据不认命名空间**：只取 localname 比对，把 WPS 写的合法 `w14:textFill`（styles.xml 每个
  样式的 rPr 都有，实测 238 处）记成违规，并在「修复」时把它们挪到容器末尾——等于把合规标记改坏。
  现改为只判 `w:` 命名空间子元素，扩展元素原地保留并输出 `EXT` 计数。同一文件用 Word 另存 0 违规、
  经 WPS 存一遍 238 违规，就是这一条造成的假红。
- **`_reap_word_pids` 从未生效**：`flt` 赋值行末尾多一个逗号使其成为元组，下一行字符串拼接必抛
  TypeError，而整块被 `except Exception: pass` 吞掉——「Word 渲图超时按 PID 精确收尾」这条
  自 v0.1.10 起 promised 的机制实际什么都没杀。现按 PID 收且不依赖进程名（WPS 侧进程名不同）。
- **WPS 真实 ProgID 更正**：旧文档写「电子表格 `ET.Application`、演示 `WPP.Application`」，实测
  12.1 上注册的是 `KET.Application` / `KWPP.Application`，那两个名字根本没注册。

### 实测记录（同装两套的 Windows 机器，2026-12-16）

- KWPS 支持 `Documents.Open` 四参、`Repaginate`、`ComputeStatistics(0/2/3)`、`Range.Information(3)`、
  六参 `ExportAsFixedFormat`（导出 PDF 与 Word 字节数一致）、`SaveAs2` 存 `.doc/.rtf/.wps`；
  KET 支持 `CalculateFullRebuild` / `SaveAs(51)`；KWPP 支持 `TextFrame2.TextRange.BoundHeight`
  与 `Slide.Export`，但**写 `Visible` 抛 HRESULT**，静默只能靠 `WindowState=2`（实测置 2 后开文档零可见窗口）。
- `app.Name` 在 WPS 上是仿冒的（KWPS 返回 "Microsoft Word"），`app.Build` 表格侧只给裸构建号，
  两者都不能判族；WPS 的 `LocalServer32` 在四个注册视图里都查不到但激活正常，所以可用性只能真起一次验。
- 一次 KWPS 激活新起 2 个进程，`Quit()` 收掉这两个、用户原有实例无损；`.wps` 往返后页数/字数不变。
- 金山命令行入口必须用 `kwpsconvert.exe`——直调 `wpscli.exe` 被父进程签名校验拒。
- 名册 `regress --full` 26 格全绿。

### 未验证（诚实条目）

- 只装 WPS、没装微软 Office 的机器上 `Word.Application` 是否被 WPS 顶替：本机两套都在，验不了；
  判族按 CLSID 全长兜底，两种情形都覆盖，但仍需一台纯 WPS 机器复核。
- 复杂中文文档（域、自动目录、题注、文本框、竖排、公式）上 Word 与 WPS 的分页是否一致：
  本机三个简单样本逐项相同，不足以外推。
- WPS 个人版／专业版差异、`.wps` 原生输出的格式码、以及自动更新写断 COM 注册（报 80040154）的复现。


## v0.1.11 - 2026-12-16

发布卫生版：技能行为零改动，只清发布物里的作者环境痕迹。

### 修复

- **样本元数据作者字段抹除**：`fixtures/sample-formulas.xlsx` 的 `lastModifiedBy` 此前带生成机上
  Office 账号的真实姓名（打开复存所致），现重置为中性值；单元格内容、公式与缓存值逐字节保持，
  名册判据不受影响。
- **开发日志措辞中性化**：「实测」（5 个文件 8 处）与「作者环境自用版」（1 处）改为「实测」
  「作者自用版」，去掉绑定作者机器的叙事口吻；语义不变。

## v0.1.10 - 2026-12-15

按第六份外部复测报告（v0.1.9 复测：N1–N5 全收，残留两条判据口径）与 v0.1.7 装机实测报告
（其通道层 P1-1/P1-2/P1-3 经核实在 v0.1.9 里一条未动——复测报告只回归了旧四条，没覆盖这批）落实。
本轮原则照 §5 纪律：新开执行路径必在同格带判据，不另开靶面。

### 新增

- **`doctor` 自证入口身份（`TREE` / `STAMP` / `MANIFEST` 三行）**：同名副本可以逐字节一模一样——自用目录、插件材料化到 `~/.dsh/skills/doc-work`、`node_modules` 安装副本、仓库工作副本，名字都叫 doc-work，跑错一侧只会**静默**换掉名册与依赖口径（外部表现是"明明本机有依赖却重下一整套"）。`TREE` 按脚本自身路径与目录内容判形：`stamp(插件材料化副本)` / `node_modules(安装副本直跑)` / `git(仓库工作副本)` / `plain(普通副本)`；`STAMP` 读材料化戳（有戳即插件下发，打 plugin／版本／srcHash／时间，无戳即本机自建）；`MANIFEST` 打名册绝对路径与格数——两侧格数不同，顺带指出这轮用的是谁的判据。名册加 `doctor-identity` 格守三行齐。
- **名册补形**：`pptx-com-rows` 加第二步「剥掉 PATH 复跑 pptx-check」——P1-2 那类壳硬编码从此在同格有硬判据（含 `[WinError 2]` 即红）；`chapter-outline` 格扩成四笔反形态（夹空格 / 章形代码行 / 多汉字终端行 / 样式继承字号章题），R1/R2 钉进既合格；`doctor-identity` 补 `requires.caps` 并加 `SHELL`/`EXCEL_COM` 断言。

### 修复

- **`setup_probe.py` 的 `import docwk` 在 `scripts/` 落 `.pyc`**：跑过一次预检（`docwk.py setup` 内部即调它）之后，**下一轮** `lint` 与名册 `pycache-hygiene` 判红——红因在上一轮的探针，不在被测格，现场极易误读成"刚才的改动引入了污染"（本机为此多跑一轮全量才定位）。修法：`import` 之前置 `sys.dont_write_bytecode = True`。名册加 `probe-hygiene` 格（`pyliteral` 直跑预检＋`no_pycache` 断言；缺核心库的机器按 `requires.caps` 自动 SKIP，不判红）。
- **子进程 `.ps1` 全被默认执行策略拦死（装机报告 P1-1，本轮最重）**：Windows 客户端 5.1 默认 Restricted，而 docwk.py 的 10 余处 `[PS_SHELL, '-NoProfile', '-File', …]` 一个旁路都没带——render/setup/selftest 全线假失败，setup 还把拦截误报成「三源皆败多为网络」。现统一走 `PS_HEAD = [PS_SHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass']`；进程级旁路可被组策略（MachinePolicy）压住，那种机器上 setup 改为点名「执行策略被锁死」而非网络。doctor 补 `SHELL`（本轮用的壳与无旁路策略）与 `EXCEL_COM` 两行（装机报告 P2-2：这两类根因本应开局 30 秒被点名）。
- **壳解析统一三级兜底（装机报告 P1-2）**：`pwsh → powershell → %SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe`。`pptx_check.py` 曾硬编码 `'pwsh'`（全仓唯一没兜底的一处），无 pwsh 机器上「文字溢出/形状越界」两条旗舰判据整轮静默失效——v0.1.7 修「诊断行吞断言」修的是消费端，启动器名字死在装机首日。现与 xlsx_check 同口径，名册 pptx-com-rows 格第二步专验此事。
- **Word 渲图超时的孤儿进程（装机报告 P1-3）**：旧链路 300s 到点杀的是 powershell，ps1 的 finally 来不及跑，遗留无窗口 WINWORD——下次 render 起手把它当幽灵收拾，误杀风险在用户这边。现 `word_pagepng.ps1` New-Object 前拍 PID 快照、把本次新起实例写进 `-PidFile` 回执，Open 前置 `AutomationSecurity=3`（带宏文档的模态框是挂到超时的常见成因），分步耗时 `T_OPEN/T_REPAG/T_EXPORT` 走 stderr；docwk.py 侧 `TimeoutExpired` 后按回执 PID 精确收尾（判据与三个 ps1 的「有窗口＝你在用，绝不代关」对齐），再落降级链。
- **R1：多汉字代码行被计缺级标题（第六轮残留①，误红向）**：N4 的排除只走 `is_code` 内容判据，而它第一道闸是「汉字≥6 不判代码」——带中文说明、章形态起头的终端行照旧吃红（评测者自己的报告就是活样本）。现 `m()` 采集格式信号 `codefmt`：段 `w:shd` 实底纹或 run 的 `w:ascii/w:hAnsi` 命中常用等宽字体名（Consolas/Courier/Menlo/JetBrains Mono…）任一即代码形态，与汉字数无关；`spec_of` 的代码段＝内容闸 or 格式判据。**排除代码段自此不再单靠内容判据。**
- **R2：样式继承字号的章题整批漏检（第六轮残留②，漏检向）**：`outline_missing` 的判红闸挂着「run 有显式字号」，而真实稿子标题常只在样式里定义字号——这类段缺 outlineLvl 时零出声。与 R1 同一门槛的两面，一并收：新增 `outline_inherited` 计数（形态命中＋无级别＋无显式字号），check 打 `WARN 章形标题靠样式继承字号 N 段` 并给改法。**不判红**：误红代价高于出声，判红要等格式排除面铺够再议。
- **入口建议语与现实不符（装机报告 P2-3）**：doctor 缺库行与缺库异常都在推荐 `pwsh -File scripts/docwk.ps1`（只有 5.1 的机器没有 pwsh）并称「捆绑解释器核心库齐」（捆绑初装缺 pymupdf）。现改推 `powershell -NoProfile -ExecutionPolicy Bypass -File …` 等价命令，措辞改「跑 setup --core 补一次即齐」，缺 pymupdf 时点名连带后果（render 无 Word 出不了图、pdf/ocr 链退 3）；SKILL §1 与 environment.md 同口径收口。
- **lint 索引自漂一格（装机报告 P3）**：`n_scripts` 跳过 docx_helpers 与 skill_lint 两个自维护件，`indexed` 只跳前者，打出 `scripts=25 indexed=26` 的口径差。两处统一同跳，索引口径自此对齐。

### 已知代价

- Bypass 只压得过用户态默认策略：机器被组策略锁死时子脚本仍会被拦——这种形态 doctor 的 SHELL 行会打出来，setup 点名归因，不再假装是网络。
- `codefmt` 只认名单内的等宽字体名与实底纹：用自建字体名排代码块的稿子仍靠 `is_code` 内容闸，覆盖不到时会在 chapter-outline 同格暴露（outline_missing 多 1）。
- `outline_inherited` 判 WARN 不判红：漏检转成了出声，但用户要的是「必咬」时仍需人工定夺；真实论文稿若大量章题靠样式，WARN 计数会偏吵——吵是出声的方向错了，静默不是。
- doctor 新增的 `EXCEL_COM` 行每次多起一次 Excel COM（约 2-4 秒），换的是「重算链没 Excel」不再靠读者猜。

## v0.1.9 - 2026-12-15

v0.1.8 自己的副作用，当场收——正是本技能 §5 那条纪律要治的形态：**修复新开的那一面，下一轮由自己踩**。

### 修复

- **裸 venv 落点退回当前目录（P1 级卫生缺陷）**：v0.1.8 把 `_venv_python` 的落点从 `SKILL_DIR/_tmp` 改成 `tempfile.gettempdir()`。而 CPython 在 `TEMP`／`TMP`／`TMPDIR` 全被剥掉时，`gettempdir()` 的兜底是**当前工作目录**——在 TMP 被剥的宿主子进程里跑 `regress`，等于把裸 venv 建到用户的项目根上（本机当天就在工作区根长出一个 `doc-work-regress`，且因 venv 内 `python.exe` 句柄未放，删不掉）。新增 `_scratch_root()` 显式解析落点：`DOC_WORK_TMP` → 环境变量里的 `TEMP`／`TMP`／`TMPDIR`（须绝对且存在）→ 用户目录缓存 → 全落空才回退技能目录内 `_tmp`。**任何情况下都不取当前目录**。

### 已知代价

- 落点顺序里用户目录缓存（`%USERPROFILE%\.cache\doc-work`）排在环境变量之后，是为了避免无 TEMP 的机器把 venv 建进用户目录树之外的地方；跨副本仍按技能目录取键互不覆盖。
## v0.1.8 - 2026-12-15

按第五份外部评测报告（v0.1.7 复测；结论「七条修复全部真实落地，但 P1-4 的重解实现带出两条新的静默缺陷」）落实。本轮缺陷全部长在 v0.1.7 新开的那条重解路径上——**修 bug 的手段自己成了 bug**，所以改动面刻意收窄：不新增名册格，判据并进既合格。

### 修复

- **重解丢退出码（N1，P1）**：`_ensure_interpreter` 用 `os.execv` 换解释器。Windows 上 execv 是另起进程而非替换映像，父进程直接 `ExitProcess(0)`——走重解的调用**永远退 0**：`check` 打印了 `---- FAIL 合计 1` 也退 0、空参回显 usage 也退 0。这废掉的是 SKILL §3.1「FAIL 即退出非 0」，静默程度高于它要修的原缺陷（原来至少会响）。现改 `subprocess.call(...) + sys.exit(rc)`，退码原样接回。
- **重解丢参数引号（N2，P1）**：同一处 execv 靠拼命令行串传 argv，带空格的路径被拆两段——`check "…\有 空格 bad.docx"` 报 `找不到文件: …\有`，且仍退 0。本技能面向的就是中文办公文档，带空格文件名是常态而非边角。现 argv 交给 `subprocess` 引号化；实测整名在场、退码对（FAIL→1、找不到文件→2）。
- **防环标记被子进程继承（N3，P2）**：`DOC_WORK_REEXEC` 写在 `os.environ`，execv 起的进程与其后所有子进程都继承，于是嵌套调用一律不再重解；名册 `entry-interpreter` 格偏好在裸 venv 里跑 `docwk.py` 并断言 `[PY]` 在场——同一格从裸解释器起跑必红、齐库直跑必绿。现两处一起收：标记只写进传给那一个子进程的 `env`，本进程 `os.environ.pop` 摘掉（只服务一次，不往下传）。**报告建议的「把标记挪到只传给子进程的 env」不足以修这条**：重解出的进程自身环境仍带标记，`run_capture` 拿 `dict(os.environ)` 造子进程环境照样继承下去。
- **代码段被计缺级标题（N4，P3）**：`is_heading` 复活后，以章形态起头且带显式字号的代码行被 `outline_missing` 计入；分水岭只有字号（9pt 判红、不写字号判绿），含代码示例的技术稿会无端吃红。根因是 `used` 只含 `l1/l2/caps/toc`，代码段不在内。现把 `code` 的段号并入 `used`，`outline_missing` 与 `samples` 一并摘掉代码段。
- **`DOC_WORK_PYTHON` 口径与实现不符（N5，P3）**：SKILL.md 写「此时不重解」、environment.md 写「设了它……不再重解」，而代码只在 `DOC_WORK_REEXEC`／`DOC_WORK_LIBS` 时跳过，压根没判 `DOC_WORK_PYTHON`——设了它照样打 `[PY]`（走向它）。行为无害、措辞有错，两处改为「重解只会走向它」。P1-4 的原缺陷就是文档与实现不符，同一处不许多漂一次。
- **章号夹空格漏认**（报告记作「口径边界」）：「第 3 章」这种数字与「章」之间夹空格的排版写法旧判据不认。直接在 `is_heading` 放行 `[ ]?`，不留成文档里的一句「已知会漏」。
- **裸 venv 替身两处（第五轮附带观察）**：① `_venv_python` 只判 `python.exe` 在不在即复用，半成品 venv 会被直接交给下一步，实测报 `rc=106　No pyvenv.cfg file`——现复用前验 `pyvenv.cfg` 并真起一次，验不过整目录重建；② 落点从 `SKILL_DIR/_tmp` 改到系统临时目录并按技能目录取键——插件升级是整目录替换，正跨格复用的 venv 会被就地拆掉，按键也免得发布版与自用副本互踩。

### 新增

- `entry-interpreter` 格由三步升成五步，加的是**重解路径自己的判据**：裸 venv 跑 `check` 已知 FAIL 样本必须退 1 且 `[PY]` 在场（治 N1）；带空格且不存在的文件名必须整名回显并退 2（治 N2）。旧三步全断言 exit 0，等于把缺陷写成通过条件——正是报告第七章「断言期望与缺陷后果同形」的复发，本轮把它反过来用。
- 章样本 `chapter-outline.docx` 加两笔反形态：「第 3 章」夹空格变体（必须在 `outline_missing` 里）、一行以章形态起头的代码（必须不在），`tools/make_fixtures.py` 的自检同步。

### 已知代价

- 重解由 `execv` 换 `subprocess.call`：父进程要多驻留等子进程退出（只为接退码，不干活），代价是多一个进程与几毫秒；换来的是引号与退码都归 `subprocess` 管。
- `DOC_WORK_PYTHON` 的语义是「候选序第一位」，不是「关掉重解」。真要把当前解释器钉死，设 `DOC_WORK_LIBS`（视为你在自己管依赖）或干脆别改环境。
- 报告建议新增的 `entry-exitcode`／`entry-nested` 两格**不做**：判据已并进 `entry-interpreter`；另开格只是给下一轮评测多一个靶面（SKILL §4 的默认动作是不写）。
## v0.1.7 - 2026-12-15

按第四份外部评测报告（v0.1.6 实跑，自建对抗样本；结论「四类格式链路真实可用，但四条 P1 均属文档承诺与实现不符」）落实。四条 P1 全部复算成立、全部改到行为层，并按报告第七章补六格**反形态**样本——旧名册看不见它们的共同原因是样本形态与判据假设同形。

### 修复

- **章式标题安全网永久失配（P1-1）**：`collect_spec.py` 的 `is_heading` 用 `chr()` 逐字拼正则，「章」后多拼一个右方括号，正则把它当字面量，于是 `第N章` 一支永不匹配（实测 `第一章 绪论`→False、`第二节 方法`→True），`outline_missing` 对章式标题恒为空——「标题缺 outlineLvl」这条不变式永远 PASS。现整条改为非捕获交替 `^(?:第…章|第…节|N.N)`；顺带修同支字符集缺「十/百」导致 `第十章`/`第十八章` 也漏。
- **样式型标题落空不再静默（P1-1 掩护效应）**：只带内置 Heading 样式、body 无 `w:outlineLvl` 的稿子，`heading.l1.count` 报 0 而 `outline_missing` 也 0，标题规格整段落空却全绿。现 `m()` 采 `pStyle`/样式显示名，spec 出 `heading.style_only` 与 `style_names`，`check` 在 l1 为 0 且 style_only>0 时打 `WARN 标题只带样式名 N 段` 并给改法。
- **`normalize` 的「修」经总入口不可达（P1-2）**：入口按 argv 里有无 `--fix` 二选一——不带就强制 `--check`（只读），带了又把底层不认的 `--fix` 原样透传（`unrecognized arguments`），两条路都修不了。现缺省即修、`--check` 只查、`-o/--output` 一并转发；底层 `ooxml_normalize.py` 加 `--fix` 别名（与缺省等价）并让 `--check/--fix` 互斥，入口与底层参数集对齐。
- **PPT 溢出/越界两条被诊断行吞掉（P1-3）**：`pptx_measure.ps1` 的 `GHOST_CLEAN` 用 `Write-Output` 落进 stdout，`pptx_check.py` 整段 `json.loads` 抛 `Extra data`，两条版式断言整行消失、只剩一句 WARN——真阳性被丢弃（与已修的 Excel 侧缺陷 B 同根因，当时只收了 xlsx）。现诊断改 `[Console]::Error.WriteLine`，消费端照 `xlsx_check.py` 只取首个 `{` 行；`word_measure.ps1` / `word_pagepng.ps1` 同型隐患一并收口，`render` 的 stderr 一并回显给用户。COM 不可用时的 WARN 文案加一句「两条本次未验，别当通过」。
- **主入口与启动器解释器口径不一致（P1-4）**：捆绑优先只写在 `docwk.ps1`，而 SKILL.md 让 `python scripts/docwk.py` 当主入口——裸系统 Python 上照文档跑 `selftest` 直接红（实测 `-S` 模拟裸解释器：`No module named docx` 退 2）。现 `docwk.py` 内建同一候选序（`DOC_WORK_PYTHON` → 宿主捆绑 → PATH，商店 0 字节占位照淘汰），本解释器缺核心库时找一个齐库的**重跑一次**并打 `[PY]` 行，`DOC_WORK_REEXEC` 防环；没有齐库候选就原样跑，把缺库报成人话（不再挂在「这是脚本 bug」那句上）。`doctor`/`setup` 不参与重解。
- **`doctor` 的 `PYLIBS` 逐库实测（P1-4 附带）**：以前只报库目录、不验库在不在，裸解释器被静默放行到 selftest 才炸。现打 `docx=ok pptx=MISS …` 并在缺库时给两条出路；顺带补 `PPT_COM` 行（pptx 两条版式判据的依赖面，以前无处可查）。
- **子命令空参泄漏内部异常（P2-1）**：20 路子命令里 14 路空参打的是 `docwk 失败: IndexError: list index out of range`（退码 2 对但话不说清）。现在入口层按子命令校验（`NO_ARG_SUBS` 之外必须有位置参数），直接回显从顶部 docstring 取的该行用法。
- **`fill` 对非 ASCII 占位符静默空转（P2-2）**：`TOKEN` 限定 `[A-Za-z0-9_]+`，模板写 `{{姓名}}` 时改动数 0、退码 0、产物原样留着——与本技能自己的零静默计数原则不自洽。现放宽为 `\w+`（中文占位符真替换），且形态像 `{{…}}` 却没被认下的段落打 `WARN 未识别占位形态 N 处`。
- **名册能力探测首跑假阴性（P2-3）**：报告两次跑出「缺能力 pdf2docx / rapidocr」的 SKIP，同一解释器稍后实测两者都在。现探测失败先踢掉 `sys.modules` 里半途而废的同名包再试一次，两次都不过才认缺；SKIP 文案附上自查命令（`docwk.py doctor` 的 `PYLIBS` 逐库行）。
  本轮满档实测又抓到一例同族：`doctor` 的 Word 试探刚收完 Office 进程，紧随其后的 `thesis-e2e` 就被判「缺能力 word」——COM 起进程连抛 80080005。现 COM 类能力（`word` / `excel` / `powerpnt`）给三次机会、间隔 6 秒，并在重试前作废同进程的 `_CAPS` 缓存（否则重试读的还是那个假 False）。三处 COM 探测（Word/Excel/PowerPoint）起进程前**先收拾没有主窗口的僵尸**——实测反复试探会积到 6 个无主 WINWORD，此后新起的 COM 实例直接挂到超时，名册就连着假 SKIP（有窗口的一律不碰，与三个 ps1 同规矩）。
- **`doctor` 不再替用户关 Word（顺手修的真隐患）**：它的 Word 通道试探在开头与 `finally` 各来一次 `Get-Process WINWORD | Stop-Process -Force`——无条件杀，等于把用户正编辑到一半的文档关掉且不保存。`word_measure.ps1` / `pptx_measure.ps1` / `xlsx_recalc.ps1` 早有「只收拾没有主窗口僵尸」的规矩，此处对齐（这也是上面那条 COM 假阴性的诱因之一）。
- **维护脚本也会长字节码（顺手收 v0.1.5 那条的尾巴）**：`tools/make_fixtures.py` 回读形态时 import `collect_spec`/`docx_helpers`，却没置禁用位——并行的重生成把满档名册的 `pycache-hygiene` 格撞红（`RED … 步骤1 跑完技能树长出字节码: scripts`）。现同 `docwk.py` 置 `sys.dont_write_bytecode` 与环境变量，该格复绿；这也证明那格是真在跑的守门。
- **僵尸判据放宽到「应用壳窗口」（同一根因的第二半）**：只按 `MainWindowTitle` 为空判僵尸不够——被半路杀掉的自动化实例常留一个标题就叫 `Microsoft Word` / `Word` / `Excel` / `PowerPoint` 的空壳窗口，它占住 Office 单实例语义，让后续 `New-Object` 挂到超时（实测：这么攒下 6 个 WINWORD 后，名册 `thesis-e2e` 连吃「缺能力 word」假 SKIP；清到 0 后单次探测 11.9s 即 `WORD=16.0`）。现四个 ps1 与三处能力探测、`doctor` 的清理段一律判「空标题 **或** 标题无 ` - ` 且正好是应用名」。**真开着文档的窗口标题必带「 - 」，一个不碰**；代价是用户停在 Word 起始页（未开任何文档）时会被收拾掉——那里没有未保存内容。
- **名册执行器一格一清而非一步一清**：旧写法每步 `rmtree` 临时目录，`normalize → 复验` 这类跨步接力拿不到上一步产物（新格 `normalize-fix` 首跑就撞在这）。改为每格开头清一次，同格步骤共享目录。

### 新增

- **六格反形态名册**（报告第七章逐条落格）：`heading-style`、`chapter-outline`、`normalize-fix`、`fill-cjk-token`（quick）＋`pptx-com-rows`、`entry-interpreter`（full）。每格都靠新造的合成样本植入缺陷：`heading-style.docx`、`chapter-outline.docx`、`order-violation.docx`、`fill-cjk.docx` + `fill-cjk-values.json`、`deck-overflow.pptx`（生成器一并加形态断言与禁词回扫）。
- **执行器两个新件**：`venvpy` 步型（用临时裸 venv 复现「PATH 上是裸 Python」的机器形态）与步骤级 `env`（null 表示该步要「没有这个变量」）；`{TMP}` 之外新增 `{PY}` 占位符。能力表补 `python_pptx`（包名，旧表有名字但 `_cap` 落到 `_has_module('python_pptx')` 必假——导入名是 `pptx`）、`powerpnt`、`venv`、`py_alt`。
- `pycache-hygiene` 格补 `requires.caps`（生成器的名册一致性断言「除自证格外每格都标 caps」此前一直在静默 FAIL）。

### 已知代价

- `entry-interpreter` 格含 `doctor` 的 COM 探测与一次 selftest，满档跑约 2-3 分钟；quick 档不含它。
- 报告建议的「Heading 样式型文档让 `l1` 计数非 0」我们**只做告警不做推断**：本技能判标题的口径是 `w:outlineLvl`，改成读样式链会让既有规格表大面积漂值，属破坏性变更，留待单独议版。

## v0.1.6 - 2026-12-15

### 修复

- **`docwk.py lint` 吞参数**：`cmd_lint` 构造子进程时不带 `argv`，`--skill/--scripts/--private` 全部丢失——「文档与脚本分两处」的布局（自用副本即此形态）跑 lint 直接 `FileNotFoundError: ...\scripts\SKILL.md`，只能绕过总入口裸调 `skill_lint.py`。现原样透传，usage 行同步标注参数。实测修后自用侧 `lint --skill … --scripts … --private` rc=0。

## v0.1.5 - 2026-12-15

按第三份外部评测报告（实机全流程＋A/B 对照，综合 4/5 推荐安装）修包装层三条。本轮**不动任何判据本体**：报告 5 项里问题 2（未上架）属目录侧年龄门，问题 5（依赖面标注）属文案，均不涉及代码行为。

### 修复

- **技能树不再长字节码（报告问题 3，根因比报告更深一层）**：报告观察到「任何脚本 import 即在技能 scripts 目录生成 .pyc，测后仍在」。修的时候查出**主犯是本技能自己的守门**——`skill_lint.py` 判据 3c 用 `py_compile.compile()` 逐个语法自检，该 API 无视 `PYTHONDONTWRITEBYTECODE` 与 `sys.dont_write_bytecode`，跑一次 lint 就在 `scripts/__pycache__` 落一整套 .pyc（实测 22 个）。现：3c 改 `compile(src, f, 'exec')` 内存编译（同样抓得住半截文件，自证行加 `内存编译=N` 计数）；`docwk.ps1` 置 `$env:PYTHONDONTWRITEBYTECODE`、`docwk.py` 同置 `sys.dont_write_bytecode` 与 `os.environ[...]`（后者为让 `run_capture` 派生的子脚本进程一并继承，只挡入口则子进程照污染）。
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

### 变更（相对作者自用版）

- 解释器、Node、LibreOffice、PDF 扩展库、样本与临时目录全部改为环境变量 + 自动探测，不再有写死的安装路径；
- 工作区目录约定改为中性占位，由宿主自行替换；
- `python` 不在 PATH 时改用 `scripts/docwk.ps1` 启动器（候选顺序见文件头）。