# fixtures/ —— 名册回归的合成替身样本

**这里每份文件都是程序合成的，不含任何真实个人信息**：人名、单位、学校、编号、日期一律是
「示例人员 / 示例科技有限公司 / 某某大学（示例）/ 20XX-XX-XX」这类占位；没有电话、邮箱、证件号，
也没有来源项目的题材词。名册（`scripts/regress_manifest.json`）原本挂在真实文件上，那些文件既带
隐私又大，绝不进仓库；本目录提供形态等价的替身，让名册在任何机器上都能跑绿，缺能力则自动 SKIP。

## 重新生成

```
python tools/make_fixtures.py              # 一条命令重生成全部样本（幂等覆盖）
python tools/make_fixtures.py --check       # 只验形态，不改文件
```

脚本自带形态自检：逐份打印页数 / 字节数 / 关键形态计数，末尾给 `---- 形态断言 共 N 项 FAIL M`。
任一项没过就退非零——**别把没自证过的样本交给名册**，也别为了让脚本过而删断言。

- PDF 扩展库（pymupdf / pdf2docx / rapidocr）走环境变量 `DOC_WORK_LIBS`，或仓库自带的 `libs/`；
  两处都探不到时脚本打印一键补命令（`python scripts/docwk.py setup`；配方详见 `references/environment.md` 常驻库包节）并退 3，不猜固定路径。
- 关键词只有一处真相：`tools/make_fixtures.py` 里的 `KEYWORD`，名册 `ocr-golden` 格的
  `file_contains` 必须与它一致——脚本会回扫名册对账，不一致直接 FAIL。
- 样本总上限 1MB（当前约 469KB / 13 份）；原件是 3MB 以上，替身只保留「会翻车的那个形态」，不追求篇幅。

## 每份样本守的边界

| 样本 | 名册格 | 模拟什么翻车 | 关键形态（脚本回扫项） |
| --- | --- | --- | --- |
| `form-baseline.docx` | form-baseline | 没被动过的表单原件被 check 误红、连带 render 退 1：
  表格式表单前 60 段同样出现「标签：」形态，填空线判红是误伤 | 标签行 6、一级标题 2、表格 1；
  填空线是连续下划线字符（既无 `w:u` 也无单元格下边框）→ `line_style=none`，正确行为是 WARN |
| `pdf-broken-xref.pdf` | pdf-broken-xref、ocr-golden、quick-scanned | 非标导出件坏 xref：pypdf
  抛裸栈，读的人顺着栈去找「文件损坏」，其实 pymupdf 打得开；同一份又是无文本层的扫描件 |
  2 页、每页一整张 JPEG、0 字；尾部 startxref 数字被改成非数字（pypdf 抛 PdfReadError、
  pymupdf 重建交叉表读通）；第 1 页位图里画着 `KEYWORD`，rapidocr 实测认得出 |
| `resume.pdf` | fast-convert、quick-convert | 有文本层的普通 PDF 秒级转出可用 docx；防库缺位 /
  引擎崩 / 产物是空壳 | 2 页、每页都有文本层（207 / 89 字）；转出 docx 约 36KB（判据下限 10KB）|
| `sample-report.docx` | thesis-e2e | 整册四连：目录别名瞎猜、混合宽表崩、按页渲图谎报成功、
  越页不诚实退 3 | 封面真下划线（`w:u`）+ TOC 域目录 + 一级标题 5 带 outlineLvl + 表注与表格 +
  页脚 PAGE 域恰在 1 个部件；Word 类 COM 实测跨多页，越页渲图退 3 |
| `bookmarked.pdf` | toc-from-pdf-both | 书签链两条路的成功侧：`toc-from-pdf` 长期没被名册喂过（第七份外部评测 P1-1，死代码发了版）；且它的 dest 是 `/A(GoTo)` 形态——只认 `/Dest` 的解析器「读出 4 条书签」页码仍全空 | 2 页、三级书签 4 条（第 1 章/1.1/1.1.1/第 2 章），`toc-from-pdf` 实测退 0 且「页码全映射」 |
| `fill-badshape.json` | fill-bad-shape | `--packs` 喂进缺 `para` 键的变更包：`int(pk["para"])` 裸 KeyError（第七份外部评测 P2-2） | 43B 一条 `[{find,replace}]`；正确行为是 report 记「缺 para 键」并退 1，不 OK 不崩 |
| `heading-style.docx` | heading-style | 标题只带内置 Heading 样式、body 不写 `w:outlineLvl`：`l1` 计数落空而「标题缺 outlineLvl」也是 0，标题规格整段落空却全绿（外部评测 P1-1 的掩护效应） | 样式段 3（Heading 1×2 + Heading 2×1）、body 无 outlineLvl、无章式文本（免得和另一条判据混在一起）；`heading.style_only=3`，正确行为是 WARN + FAIL 合计 0 |
| `chapter-outline.docx` | chapter-outline | 章式标题（第一章 / 第二章 / **第十章**）没带大纲级别，而 `is_heading` 的「第N章」一支曾因正则多拼右方括号永不匹配、字符集缺「十」，安全网恒 PASS | 3 个章式段全进 `outline_missing`（=3）、`style_only=0`；正确行为是判红退 1 |
| `order-violation.docx` | normalize-fix | `pPr` 里 `jc` 排在 `spacing` 之前；总入口以前既修不了（`--fix` 不认）也不肯修（缺省被强制成 `--check`） | 2 段乱序 + 1 段正常（防「见段就报」）；`ppr_order_bad=2` |
| `fill-cjk.docx` + `fill-cjk-values.json` | fill-cjk-token | 中文花括号占位符 `{{姓名}}`：TOKEN 只认 ASCII 时改动数报 0、退码 0、产物原样留着——静默空转 | 三种形态同框：中文 `{{姓名}}`、ASCII `{{dept}}`、带空格的 `{{ 职务 }}`（后者必须出「未识别占位形态 1 处」WARN）|
| `deck-overflow.pptx` | pptx-com-rows | 真溢出＋真越界的幻灯片，用来抓「诊断行污染 stdout → `json.loads` 抛 → 两条版式断言整行消失只剩一句 WARN」 | 1 页 3 形状：小框塞 360 字（BoundHeight 远超框高）+ 一个甩到画布外的框；PowerPoint COM 实测两行都判红 |
| `sample-formulas.xlsx` | recalc-relative-out、recalc-cached-probe | Excel 重算链的两个静默假绿：
  相对输出落别处却报成功；诊断串污染 stdout 让缓存时效探针恒「调用失败」 | 5 格含 3 公式；缓存由**真 Excel 重算**
  产出（openpyxl 写不了缓存值，伪造即失真）——生成需本机有 Excel＋pwsh，缺则该样本缺席、两格按缺样本 SKIP |

## requires.caps 的口径

每格的 `requires.caps` 标的是**这台机器跑这格真需要的通道/库**，缺任一项该格就 SKIP（不判红；
`--strict` 下才把 SKIP 算红）。`word` = Word 类 COM（微软 Word 或 WPS 文字，v0.1.12 起两侧任一即算；`kwps`/`ket`/`kwpp` 单指 WPS 侧）；`kit|pymupdf` 表示两把尺子有一把就够——`render` 的
「Word 导 PDF → 光栅化成 PNG」那一步先试 LibreOffice Kit，没有 Kit 就用 PyMuPDF（`scripts/pdf2png.py`，
版面仍是 Word 定的）。所以只装 Word、或只装 WPS 的机器（非 DSH 环境）也能跑 thesis-e2e，
不必设 `DOC_WORK_NODE` / `DOC_WORK_KIT_CLI`；两者都缺时这格 SKIP 而不是判红。
`pymupdf` / `pdf2docx` / `rapidocr` / `python_docx` 按命令实际 import 的库标，缺库即 SKIP。
`python_pptx` 是包名（import 名 `pptx`，两个写法都认）；`powerpnt` = PowerPoint COM，只被 pptx 的溢出/越界两条用到；
`venv` / `py_alt` 只服务 `entry-interpreter` 格：前者要能开裸 venv 当替身，后者要候选序（`DOC_WORK_PYTHON` → 宿主捆绑 → PATH）里存在一个核心库齐的解释器——重解才可能成。
名册的临时目录是**一格一清**（不是每步一清），所以同格内步骤之间可以接力上一步的产物。

## 加样本的规矩

1. 新格要样本，先加进 `tools/make_fixtures.py`（别手工往这里丢文件），并在脚本里加对应的形态断言；
2. 样本只留「让判据有东西可数」的最小形态，宁小勿全；
3. 内容改动只准用占位词，禁词回扫（脚本里的 `BANNED`）命中即 FAIL。
