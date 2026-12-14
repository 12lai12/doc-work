# 静默假绿与禁区（本技能只收这一类）

> 收录判据见 SKILL.md §4：**只收「所有检查 PASS 结果仍错」和「环境常数」**，每条必须带探针。
> 「模型看报错就会」的坑一律不收；修得掉的 bug 修脚本，不写在这里。
> 本文件曾被当成垃圾桶（21 条叙述）。原条目去向：§0→fill_docx 已合并 run；§2/§17→脚本已加进程清理与超时；§3/§4/§7→formats/word.md 流程；§5/§6/§16→environment.md；§9/§14→verify_format 不变式；§10/§11/§13→已是通用工程常识；§20→脚本已修。**别再写回来。**
> 条目里的实测数值均为**量级示例**，按你的机器与文档重测为准；标「环境相关」的条目依宿主环境而定，换机器先用探针复验。

## 1. 读不到 ≠ 没有（容器漏扫）
- 触发面：文本框、v:shape/v:line、w:pict、表格、页眉页脚、脚注尾注都不在 d.paragraphs 里；图注编号换一种写法（图3-1 / 图A.1）就统计成 0。
- 假绿长相：断言全 PASS，实际「封面缺六行字段」「图注未被引用=0」只因为没扫到；残留计数显示 0，其实没删净。
- 探针：`docwk.py spec IN.docx` 打印的 SCANNED（段落/表/文本框/图四计数）＋未识别数；跟你肉眼所见不符就别下结论（`docwk.py check` 已把未识别列为不变式，非 0 即红）。
- 处置：核验一律复用 collect_spec 的遍历口径；判「清干净」用残留计数，不用「看起来没字」。

## 2. 首行缩进多乘 100（渲染才见）
- 触发面：手写 w:ind，把「2 字符」换算成 200 又乘 100 写成 20000。
- 假绿长相：XML 里数值「有」、逐项断言全绿；Word 打开整段首行从版心外开始，像缩进写反或成了悬挂。
- 探针：`docwk.py check 交付.docx` 的「首行缩进疑似多乘100 处=0」（firstLineChars > 400 即红）。
- 处置：w:firstLineChars 单位是百分之一字符，传 200 就是 2 字符；只有 w:firstLine（twips）才按字号换算。

## 3. 表格撑宽溢出版心（把照片挤到页面外）
- 触发面：tblInd 非零；表宽/列宽按内容重算；tcMar 左右边距没计入列宽合计。
- 假绿长相：每个宽度属性「看着都对」，Word 里表格右缘戳进右边距、单元格里的贴图消失（被推出页面）。
- 探针：`docwk.py check 交付.docx` 的「表格溢出版心 张=0」（判据 tblInd + ΣgridCol ≤ 版心 twips，版心从 sectPr 算）；再加 `docwk.py render` 看右缘。
- 处置：tblLayout=fixed + tblW + 逐列 gridCol/tcW（docx_helpers.set_table_layout）；tblInd 归零或居中。

## 4. Word 打印会吃掉「段末空格的下划线」
- 触发面：用「标签：+ 一长串 underline=single 的空格」做封面填空线。
- 假绿长相：编辑界面看得见线、run 属性里也有下划线、断言全绿；打印/导出 PDF 一条线都没有；折行时线还长短不一。
- 探针：`docwk.py render IN.docx --out <任务目录> --pages 1` 后跑 `layout_probe.py`——同一组线的 x0/x1 必须相同；再页图肉眼确认。
- 处置：要「每条等长、右端齐、打印必显」用单元格下框线 tcBorders/bottom；要「线跟文字走」用 run 的 w:u。两者混用会出「线只在最后一行下面」。

## 5. LibreOffice 直渲 docx 不是版式真值
- 触发面：拿 Kit/LibreOffice render 直接渲 docx 的图判版式（尤其无边框表格、0.75pt 细线）。
- 假绿长相：渲图看着「表格框没清干净」「线变浅灰」，于是去改 XML 越改越歪；或反过来 LO 正常而 Word 打印异常。
- 探针：同一页两条通道各渲一次对比：`docwk.py render`（看 `CHANNEL=word`）vs 强制降级（Windows PowerShell `$env:DOCWK_FORCE_KIT='1'`，bash 系 `DOCWK_FORCE_KIT=1 docwk.py render …`；看 `CHANNEL=kit`）。
- 处置：判版式一律走 Word 通道（Word 定版式、Kit/LO 只做像素化）；COM 受限或无 Office 的机器才降级，并在交付说明写明通道。

## 6. PDF 文本层不含版式（照 text 重写＝毁模板）
- 触发面：模板类 PDF（海报/表单/单页设计稿）用 extract_text() 的结果「重写」。
- 假绿长相：抽文本字数、关键词断言全中；交付后用户看到「照片没了、配色没了、栏宽全变」。
- 探针：`docwk.py pdf 原件.pdf -o 目录` 的逐页字数 + 内嵌图落盘对账；原件首页渲图必须与交付页图逐项可比。
- 处置：先渲原件页图 + 抽内嵌资产，照图重建 docx，内容只写进生成器头部的内容源；禁止直接编辑 PDF。

## 7. Word 页数 ≠ LibreOffice 页数
- 触发面：目录页码、页数断言、单页适配循环。
- 假绿长相：按 Kit/LibreOffice 页数回填目录，Word 里整体差 1 页；页数断言「通过」但打印错位。
- 探针：同一文件 `word_measure.ps1`（PAGES=）与降级通道 convert 的 pageCount 并排打出来——差值是多少以你这台机器、这份文档实测为准（示例观察：Word 15 / Kit 16，差值稳定在 1 页）。
- 处置：页码与页数一律以 Word 为准；无 Word 只能走 `toc-from-pdf` 口径时，把通道与可能的差值写进交付说明，不追平。

## 8. 受限沙箱下 COM 报 80080005（不是没装 Word）
- 触发面：受限执行模式（禁命名管道/跨进程 RPC 的沙箱）里跑 Word/Excel/PowerPoint COM。环境相关：宿主放权后三件套通常全部可用，以 `docwk.py doctor` 实测为准。
- 假绿长相：报「类未注册」式的 80080005 或 0x800A13E9，看着像 Office 坏了，于是去修环境——其实是模式问题。
- 探针：`docwk.py render IN.docx --out <任务目录> --pages 1` —— 打印 `CHANNEL=kit`/`CHANNEL=lo` 或退出码 4 就是 COM 被拦；`CHANNEL=word` 则是通道正常，别再去修 Office。
- 处置：降级 Kit/LibreOffice（convert/render）并在交付说明写明通道；要 COM 就得按宿主规则放权到不受限的执行模式，不是装软件。

## 禁区（不是坑，是禁止动作）

- 禁止用 LibreOffice 直渲的 docx 图判断版式；禁止拿 extract_text 重写模板类 PDF。
- 禁止在 `scripts/` 里现写「等价脚本」绕过路由表；新的通用函数必须登记进 SKILL.md 脚本索引。
- 禁止把某份稿子的数值（页数、线宽、体积、x0/x1）写进 SKILL.md 或本文件——那属于 `<任务档案目录>`。
- 禁止「记一条坑代替修一次 bug」：能修的当场修脚本，修完把文字删掉。

## 9. PPT 整册手画（Blank 版式 + 文本框堆出来）
- 触发面：拿到模板不盘版式，直接用 `slide_layouts[6]`（Blank）逐页 `add_textbox`/`add_shape`。
- 假绿长相：文件能打开、能放映、`pptx-check` 的溢出/越界也全绿；但一册 0 占位符、上百个文本框，换模板等于重做，改一个字要重新量坐标。
- 探针：`docwk.py pptx-check IN.pptx` 的「非整册手画」（Blank 占比 ≥80% 且占位符 0 即 WARN）；`pptx-spec` 里的 `layout_usage`/`counts.placeholders`。
- 处置：先盘版式（`pptx-spec`）→ 模板有样页就克隆（python-pptx 复制版式页；可选外部工具 pptx-automizer，见 references/environment.md），只有版式就填占位符（`docwk.py pptx-fill`）；画形状只在无模板且无版式时用，并写进交付说明。

## 10. PPT 逐页读图（最贵的省事）
- 触发面：为了判断"排版好不好"，对每一页 `pptx-render` + 读图；一册 20 页就是 20 次读图。
- 假绿长相：看起来"验过了"，其实每张图都要钱、要上下文，且人眼很难从缩略图看出文字溢出——真问题是"文字被挤出框"，读图反而看不出。
- 探针：`docwk.py pptx-check IN.pptx` —— 文字溢出用 PowerPoint COM 的 `TextFrame2.TextRange.BoundHeight` 对比 `Shape.Height`（量级参考：23 页 / 283 形状 2 秒，示例值按你的机器实测为准），越界用几何算，全都不产生图片。
- 处置：默认不渲图；只在两处渲——① 要交"我看过"的凭证（≤3 页）；② 判断设计观感。其余一律走量测。

## 11. Excel 公式"有值"其实是旧值（或根本没算过）
- 触发面：用 openpyxl 写公式后直接交付；或改完数据没让 Excel 重算就发出去。
- 假绿长相：Excel 一打开数字自动跳对，看着没问题；但发给用 openpyxl/pandas/WPS 预览的人，读到的是 `None` 或**上次算出来的旧数**——两种都"看起来有值"。
- 探针：`docwk.py xlsx-check IN.xlsx` 的「公式都有缓存值」「重算后错误值」「缓存与重算一致」三项（内部用 Excel COM `CalculateFullRebuild` 真算一遍再对比，不读图；环境相关：仅 Windows＋Excel，无 COM 时此项判据不可用，须向用户声明未重算）。
- 处置：任何带公式的交付件，最后一步固定 `docwk.py xlsx-recalc 草稿.xlsx 定稿.xlsx`；易变函数（NOW/RAND 等）天然每次不同，已降级为 NOTE。
