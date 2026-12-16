# 格式附件 · Word (.docx)

## 定标量什么（spec 项）
页面/节（尺寸、边距、装订线、分节符位置与起始类型）；样式表（正文/各级标题的字体字号行距缩进，注意 w:eastAsia 与 w:ascii 分开）；标题编号方案；页码域与页脚引用；目录条目格式与页码；封面字段机制（缩进/制表位/下划线空格）；图表注格式。**每个数值记出处段落索引或 sectPr。**

## 执行用什么
python-docx（环境里已装就直接用，部分宿主的自带 Python 预装了它；否则 `python -m pip install python-docx`，或把装了它的解释器指到 `DOC_WORK_PYTHON`）。装没装一条探针：`python -c "import docx; print(docx.__version__)"`。改既有文件优先读改 XML 元素（pPr/rPr/sectPr），赋值 .text 会毁 run 格式。库的通用用法配合宿主的官方 office/docx 技能（若有）。

## 收口断言层（默认 0 页）
读 OOXML 断言：样式引用计数、字号分布、标点全半角计数、目录页码↔书签、制表位/缩进数值、域代码存在性。全部打印成数字。

## 渲染预算
默认 0 页；**有封面/表格必渲第 1 页**（线端对齐只认 `layout_probe` 的 `hlines`），其余只在版式风险点（对齐改动、分页敏感）渲改动页，一次出齐再读图。
判版式/页码**优先走 Office COM——Word 或 WPS 文字（KWPS，`word_pagepng.ps1 -App auto` 先微软后 WPS）**：探针 `python scripts/docwk.py doctor`，`WORD_COM = ok <版本>` 就能用 `pwsh -File scripts/word_pagepng.ps1 -Path 成品.docx -Pages 1 -OutDir <新建目录>` 出该套件版式 PNG、`pwsh -File scripts/word_measure.ps1 -Path 成品.docx` 出实测页（版本与耗时按你机器实测为准；走的是哪侧由 `SUITE=`／`CHANNEL=word|wps` 报出，`wps` 也是真值通道、口径按 WPS）。两侧 COM 都不可用（非 Windows，或受限沙箱报 `80080005`）时才改用 `python scripts/docwk.py render`，它自己降级到 Kit／系统 LibreOffice 并打印 `CHANNEL=kit|lo`，交付说明照那个值写通道。

## 目录两遍法（静态目录回填，页码只认实测）

1. 目录页先留占位（`__PG__` 之类），正文照常生成。
2. `pwsh -File scripts/word_measure.ps1 -Path 草稿.docx` 取每级标题真实页码：走 `Range.Information(3)`（wdActiveEndPageNumber，物理页）；`Information(1)` 是「调整后页码」，只在分节重编号时才该用。
3. `python scripts/docwk.py toc-patch 草稿.docx pages.json 成品.docx` 把占位换成实测页码；点前导用制表位（tab leader），别硬打省略号/空格。
4. 回填后**重跑一次第 2 步**复核：节数、页码、封面折行都没变才算完（Word 另存会改分节与页码，见「独有毒点」）。
5. 两路（Word / LibreOffice）结果不一致时以 Word 为准，把差值写进交付说明；没有 Word 的机器上 LibreOffice 就是唯一实测通道，对照项直接写「无 Word，未做双通道对照」。

## 独有毒点（每条都给了在你机器上确认的办法）
- python-docx 遇 w:jc="start"/"end" 抛 ValueError（WD_PARAGRAPH_ALIGNMENT 无映射）→ 读原始 XML 属性，别过 .alignment。
- **模板写死 GB2312 族名（`仿宋_GB2312` / `楷体_GB2312` 一类）时先查装没装——这类名字在很多机器上压根没安装，缺了还是系统级缺失（Word 与 LibreOffice 一样没有）**，不是某一种渲染器的毛病：缺了会按替代字体走，半角空格宽度与行高都和「装了该字体的机器」不同，对齐类改动因此别依赖半角空格宽度，用全角空格/制表位。怎么在你机器上确认（探针，任选一条）：Windows 读注册表 `HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts` 与 HKCU 同名键，筛名字含 GB2312 的项（注意注册表存的是**英文族名**，拿中文名去 grep 会得出「全部缺失」的假结论）；Linux/macOS `fc-list | grep -i gb2312`；渲染侧看降级通道回的 `missingFonts`。清单、装法与状态判据只在 `references/environment.md` 的字体一节（唯一出处，别在本文件另立一套）。
- LO 不给行尾空格画下划线，Word 会 → "下划线+空格"填空机制以 Word 为准，预览短了不是 bug。
- 行尾撑线优先用"下划线制表符 + 固定 tab 位"，两种渲染器行为一致；**但要求"每条线等长、且题名折行后仍对齐"时，改用表格值列 `tcBorders/bottom`**（量法：渲第 1 页后 `python scripts/layout_probe.py <图> --json` 打 `hlines`，看 x0/x1 有没有第二个值——制表位版历来各不相同、线长能差几十毫米，表格版全部同一对 x0/x1；示例值见 `verify.md`，你的数值按你机器实测为准）。
- 到底缺哪个族名、能不能装、装完是什么状态，**结论只在 `references/environment.md` 的字体一节**（本文件不复制清单，避免两处漂移）；要改状态只改那一处。
- 若用户提供了字体文件：按 `references/environment.md` 里的用户级配方装（Windows 用户级字体目录不需要管理员；Linux 走 `~/.local/share/fonts` + `fc-cache -f`；macOS 走 `~/Library/Fonts`），装完重导一次 PDF 复核，并回来改本条与 `environment.md` 的状态。
- **`.docx → .doc`：LibreOffice Kit 报 `unsupported-format`，Word 支持**——`SaveAs2($out, 0)` 一次即可（体积随文件而定，别拿别人的数字当判据）。交付要求 .doc 时靠这一步；没有 Word 的机器先试 `soffice --headless --convert-to doc`，成不成当场见分晓，不行就报用户改交 .docx，别默默改扩展名糊过去。
- 控制台中文乱码：Python 输出走 sys.stdout.reconfigure(encoding='utf-8') 或落 UTF-8 文件再读。
- **表宽与缩进这两类静默错已交给断言**：`python scripts/verify_format.py` 的「表格溢出版心 张=0」「首行缩进疑似多乘100 处=0」，判据与修法见 `pitfalls.md` §2、§3。改完表宽/缩进先跑它，再渲图。

## WPS 存过的件：`w14:textFill` 不是定序违规（2026-12-16 实测）
- 同一份 docx 用 Word 另存后跑定序是干净的；**经 WPS 文字（KWPS）`SaveAs2` 存一遍再查就报一大片**——实测一份样式多的文件报 238 项（示例值，按你的文件重测为准），全在 `styles.xml` 里各样式 `rPr` 下的 `<w14:textFill>`。
- 那是 `word/2010/wordml` 的扩展位、位置合法（Word 自己写的也在 `szCs` 之后）。老写法只比 localname 才误报；更坏的是老「修复」会把这些合法元素挪到容器末尾＝把合规标记改坏。
- 已修（2026-12-16）：定序判据只认 `w:`（wordprocessingml）命名空间的子元素，`w14:`/`wps:`/`mc:` 一类扩展元素原地保留、不计违规，只在输出加一行计数。
- 探针：`python scripts/docwk.py normalize IN.docx --check`（同 `python scripts/ooxml_normalize.py IN.docx --check`）——应见 `EXT 扩展命名空间子元素: … w14:textFill xN` 行且「违规容器合计: 0」；**EXT 行是提示、不是红**，别当缺陷报给用户。
- 口径：Word 侧另存与 WPS 侧另存不共用一次结论——件在两套之间往返过，就在当前这一侧重跑 `normalize --check` ＋ `check`。

## 汉字 run 没声明 `w:eastAsia`（写路径问题，两套 Office 都吃）
- 实测（2026-12-16）：仓库三个 fixture 的 `settings.xml` 里 `themeFontLang` 的 eastAsia 都是 `ja-JP`，且含汉字的 run 有 9~10 个没声明 `w:eastAsia`（计数以你的文件实测为准）。
- 后果：未显式声明的中文落到日文字体上，本机缺该字体时被替代 → 字宽/行高变化、整版偏移，页码与目录跟着漂。出处：python-docx issue #1601 https://github.com/python-openxml/python-docx/issues/1601 ；金山的字体兼容口径 https://www.wps.cn/article/wps-word-ziti-jianrong.html （**换 WPS 渲染也躲不过这一条**）。
- 处置（写路径）：逐 run 显式中文字体——`docx_helpers.set_font(run, ea="宋体", asc="Times New Roman")`（`w:rFonts` 的 `w:eastAsia` 与 `w:ascii`/`w:hAnsi` 分开给），别只赋 `run.font.name`；模板自带的 `themeFontLang` 顺手核一遍。
- 探针：`python scripts/docwk.py spec IN.docx -o spec.json` 看逐段 `ea`（含汉字的段落 `ea=null` 即没声明），收口看 `docwk.py check` 里的「正文中文字体 / 一级中文字体」两格；读格式一律走原始 XML（`docx_helpers.rinfo(run)` 取 `w:rFonts` 的 `w:eastAsia`），**别读高层 `run.font.name`**（只回 ascii 那一路）。
