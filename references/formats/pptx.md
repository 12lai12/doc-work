# 格式附件 · PPT (.pptx)

## 三条路，按"改动比例"选（默认第 1、2 条，第 3 条要写进交付说明）

| 场景 | 走法 | 工具（第三方依赖自备，见文末「工具来源」） |
|---|---|---|
| 有成品模板（.pptx/.potx），要**复制它的设计页**做新内容 | **克隆模板样页 + 改形状**：模板作者在 PowerPoint 里排好的页，一页一页复制过来换文字/表/图/图 | pptx-automizer 的封装脚本（装法见「工具来源」；本仓库不代管这个 node 依赖，装好后把入口路径记进档案） |
| 模板版式（Layouts）干净，要**从零排一册** | **按版式填占位符**：标题/正文/两栏/表格/图片都进占位符，字号行距由母版管 | `python scripts/docwk.py pptx-fill CONTENT.json OUT.pptx --template T.pptx` |
| 没有模板、也没有版式可用 | 才允许画形状 | python-pptx `add_shape`/`add_textbox`，或 PptxGenJS 桥（automizer 自带）；**必须在交付说明写明"无模板手绘"** |

**铁律：能填占位符就不画形状。** 判据很硬：`python scripts/docwk.py pptx-check` 的「非整册手画」一项——Blank 版式占比 ≥80% 且占位符 0 就是手画，报 WARN。历史事故（某份整册交付）：全册 Blank 版式 + 上百个文本框 + 上百个自选图形、0 占位符；结果是换模板要重画、字号行高全凭手算、后期谁也改不动（张数与个数按你的件实测）。

## 读图纪律（这一条最省钱）

**默认不渲图。** 顺序固定：

1. `python scripts/docwk.py pptx-spec IN.pptx` —— 盘模板：版式清单/占位符/字体/图片有效 DPI/每页字数。
2. `python scripts/docwk.py pptx-check IN.pptx` —— **文字溢出、形状越界由 PowerPoint COM 直接量**（`TextFrame2.TextRange.BoundHeight` 对比 `Shape.Height`），一册几十页、几百形状是秒级量完，不产生任何图片（示例：某册 23 页 283 形状约 2 秒，按你机器实测为准）。非 Windows／没有 PowerPoint COM 就加 `--no-com`，这两条降级为 NOTE，别当成已验。
3. 只有两种情形才渲图，且**一次只渲被点名的页（≤3 页）**：① 交了稿要给出"我确实看过"的凭证；② 判"设计好不好看"（这种问题 XML 永远答不了）。
4. 渲图用 `python scripts/docwk.py pptx-render IN.pptx --out <新建目录> --pages 3,7`（LibreOffice 通道：pptx→pdf→png；装了 Kit 走 Kit，否则走 `DOC_WORK_SOFFICE`）。**禁止 for 每页 render + 读图**——那是"又慢又费钱"的原始做法。

## 定标量什么

页面尺寸与比例（16:9=13.333in，4:3=10in）；母版数与版式清单（名字 + 每个版式的占位符类型，这是"能不能填"的前提）；主题字体（`theme1.xml` 的 major/minor）与实际 run 用的字体；每页文字量；图片像素与实际显示尺寸（算有效 DPI）；已有页码/页脚机制。

## 执行要点

- **占位符按类型匹配，不按名字**：模板名字五花八门（Titel/标题 1/Title Placeholder 2），按 `PP_PLACEHOLDER.TITLE/CENTER_TITLE/SUBTITLE/BODY/OBJECT/PICTURE/TABLE` 找。
- **填完删空占位符**：留着会在放映时显示"单击此处添加文本"，也会被断言记成空占位符。
- **超长自动分页**：单页要点 >6 条或 >260 字就拆页，标题加「（续）」；不要靠缩字号硬塞。
- **表格用原生 table、图表用原生 chart**：截图贴上来的"表"改不动、也过不了 DPI 判据。
- **克隆样页时**：模板页要先在 PowerPoint 里把关键形状改好名（选中 → Alt+F10 → F2），`modifyElement` 才能按名字定位。
- 交付新名，不覆盖模板；模板原件只读。

## 收口断言

`docwk.py pptx-check` 全绿（FAIL=0）＋ 至少 1 页渲图凭证 ＋ 交付说明写清用了哪条路（克隆样页 / 版式填充 / 手绘）。

## 工具来源（借用而非重造）

| 能力 | 谁做的 | 位置 / 装法 | 备注 |
|---|---|---|---|
| 读/写 pptx 结构 | python-pptx（示例版本 1.0.2，以你环境实测为准） | `python -m pip install python-pptx`；探针 `python -c "import pptx; print(pptx.__version__)"` | 只读盘点、检查、简单填写 |
| 模板样页克隆 + 文本/表格/图表/图片替换 | **pptx-automizer**（MIT，上游作者 singerla，示例版本 0.9.4） | 自备 node（可指 `DOC_WORK_NODE`）后在**你的** `<工具目录>` 里 `npm install pptx-automizer`，再包一层调用脚本 | 仓库内不代管；装好后把入口路径记进档案。它自带的 `AI-INSTRUCTOR.md` 就是作者写给 AI 的用法说明，先读那个；还带 PptxGenJS 桥 |
| 版式填占位符 | 本技能 `pptx_fill.py`（薄封装 python-pptx） | `scripts/pptx_fill.py`（入口 `docwk.py pptx-fill`） | 上游没有"版式优先"的开箱工具，这层自己写 |
| 文字溢出/越界量测 | 本技能 `pptx_measure.ps1`（PowerPoint COM，仅 Windows） | `scripts/pptx_measure.ps1`（入口 `docwk.py pptx-check`） | 这是替代"逐页读图"的关键，秒级一册 |
| pptx→pdf / pdf→png | LibreOffice Kit 或系统 LibreOffice | `DOC_WORK_KIT_CLI` / `DOC_WORK_SOFFICE` | 已由 `docwk.py pptx-render` 封装 |

**不要用**：`pptx-template`（PyPI，钉死 python-pptx==0.6.6 与 pandas≤0.24，与本技能用的 python-pptx 1.x 冲突）；Marp/Slidev（出 HTML/PDF，不是可编辑 pptx）。

## WPS 演示（KWPP）量溢出与静默（2026-12-16 实测）
- **溢出判据不必降级**：`TextFrame2.TextRange.BoundHeight` 在 KWPP 上可用、`Slide.Export` 出 PNG 可用、`Presentations.Open` 四参可用——只有 WPS 的机器照旧走 `python scripts/docwk.py pptx-check IN.pptx`（`pptx_measure.ps1` 已接套件适配层，`-App KWPP.Application` 可指定哪一侧）。
- **`Visible` 写不得**：对 KWPP 写 `Visible` 直接抛「Unexpected HRESULT has been returned from a call to a COM component」；静默改判 `WindowState=2`（实测置 2 后开文档零可见窗口——**修正了社区「演示必须亮窗跑」的结论**）。适配层探到静默失败打 `NOTE_KWPP_VISIBLE=`，此时先告知用户「办公软件会弹一下窗，跑完自己关」再决定跑不跑。
- **收尾只按本次 PID**：`wpp` 与 `wps` 一样有无窗口的常驻正常实例，不许按进程名收拾（`references/pitfalls.md` §12）；走的是哪侧由 `SUITE=` 行报出，交付说明按那一侧写口径。
- 判族/ProgID 差异（`KWPP.Application`，旧文档写的 `WPP.Application` 实测未注册）见 `references/environment.md`「Office COM：微软 Office 与 WPS」。
