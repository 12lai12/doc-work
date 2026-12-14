# 收口段 · 可断言核验项清单

服务于：收口段。原则：声明类问题读 OOXML 断言，不靠截图；版式类才渲染。每项都要打印成数字，看着没问题不算核验。

## 结论分级（手段自由，只标级别）

**这不是手段限制**：该看图就看图，该写命令就写命令，不设配额、也不要求"必须先写判据"。要管的只有一件事——这条结论属于哪一级，因为它决定出错时从哪儿查。

- 每条对外结论标级别：**实测**（有命令、有数字）／**目视**（看过渲图）／**推断**（凭旧经验）。交付说明按这三档写，别混着说。
- 目视结论只欠一句话：哪一版、看了什么、判了什么。**不欠**截图、不欠复算、不欠再跑一遍——留痕够用就行，留多了没人看。
- 同一个判断出现第二次，就把它写成命令：第一次看图是对的，**第二次还看图才是浪费**（看图每次重付 token，命令一次投入之后几乎免费）。
- 版面类目视必须来自 **Word 自己导出的图**（`pwsh -File scripts/word_pagepng.ps1 -Path 成品.docx -Pages 1 -OutDir <新建目录>`），不能拿 LibreOffice 直渲 docx 的图当 Word 版式判据（补灰线、丢细线，见 `pitfalls.md`）。非 Windows 没有 Word：这一档只能由 `docwk.py render` 打印 `CHANNEL=kit|lo` 后看图，结论级别写「目视（降级通道）」，不冒充 Word 实测。

## 收口三行（先看这三行，再看细节）

收口时先打印这三行，缺一行就不算验完。三行对应三类「绿了但其实没验」的历史事故。

1. **覆盖**：`scripts/audit_docx.py` 末尾会打「覆盖: 断言 N 项 | 封面 有/无（填空线=…）| 未识别 M | 须渲图判定的面: …」。
   凡进了「须渲图判定」的面（封面线端对齐 / 表格边框实线 / 图注样式），**必须在交付说明里写「已渲第几页」**，否则这一面等于没验。
   断言表里没有的面（新加的表、致谢、附录表）不会报错，只会漏 —— 漏的面写进交付说明，别装作验过。
2. **未识别**：`unrecognized.count` 必须 = 0（`scripts/verify_format.py` 已列为不变式）。
   它是「形态像图注/表注但不被识别」+「文本框等读不到的容器」的计数。非 0 说明**没报错只是因为没看见**。
   量法：造一条 `图A.1` 形态的图注跑一遍 `python scripts/docwk.py check`，看它进不进 `figures.captions`。历史事故：字母编号一度全被判成「不存在」，于是一批图注 `caption.count = 0`、`uncited = 0` 双双 PASS（张数按你的样本实测为准）。
3. **口径**：对外报的每个数字都要写定义 + 一条能复算它的命令，缺一不许写进交付说明。
   量法：同一份文件把四个口径各跑一遍再报数——按章相加 / `hanzi_body` / `hanzi_all` / Word `ComputeStatistics(0)`，示例值（某份整册文档）3386 / 4039 / 4770 / 约 5238，按你机器实测为准，四者天然互不相等。
   `hanzi_body` = 正文段汉字（**含附录说明与参考文献条目**，因为它们是正文段）；要「正文各章相加」就逐章求和，别拿 `hanzi_body` 冒充。

## 一次跑完全部断言（别逐项调用）
```
python scripts/docwk.py spec 成品.docx -o 实测.json                     # 采（= collect_spec.py）
python scripts/docwk.py check 定稿.docx --expect 规格表.json              # 一条命令打完不变式 + 期望值
python scripts/audit_docx.py 规格表.json 初稿.docx 修改稿.docx 定稿.docx   # 多文件一次比（无 docwk 子命令，直接跑单脚本）
python scripts/verify_format.py 实测.json                                # 只跑不变式
```
Windows 上 `python` 不在 PATH 时，以上都改用 `pwsh -File scripts/docwk.ps1 <子命令> …`。
`audit_docx.py` 退出码非 0 = 有不一致项，逐项打 PASS/FAIL 与期望/实得；`verify_format.py` 退出码非 0 = 有不变式被破。

## 清单（判据都是可打印的数字或字符串）

| 项 | 判据 | 常见错法 |
|---|---|---|
| 封面 | 四项：①规格表指定的必备字段齐全（`cover.fields_missing` = 0；要哪些字段由 `--expect` 的 spec 定，脚本不内置）；②填空线已实现（`cover.line_style` = border/underline，不是 none）；③**线端对齐只能渲图判**（见下节）；④表宽不超版心 | 用段末空格下划线；题名折行后两行线长短不一 |
| 一级/二级标题 | 数量与字号字体与规格表相等 | 正文里被误当标题的行也算进去了 |
| 正文 | 字号、`line`/`lineRule`、`firstLineChars`、`eastAsia` 四项齐 | 只设了 `font.name`，中文没走 `eastAsia` |
| 图注表注 | 字号一致且居中；编号支持 `图3-1` 与 `图A.1`（字母章号）；附录图单独计 `figures.appendix_figures` | 只认 `图n-m`，附录图注整批「消失」却照样 PASS |
| 目录 | 条目数 = 标题数；右制表位 `leader=dot`；行距与规格表同；页码来自实测 | 硬打省略号；页码凭印象写 |
| 页码 | PAGE 域所在部件 = 规格表所列（通常只有指定页脚）；`w:pgNumType@w:start` 值对 | 域混进 document.xml 或 styles.xml |
| `outline_missing` | = 0 | 补了字体没补 `outlineLvl` |
| `ppr_order_bad` | = 0（跑 `python scripts/ooxml_normalize.py 成品.docx --check`，或 `python scripts/docwk.py normalize 成品.docx`） | 手写 `w:spacing` 插到了 `w:ind` 之后；`w:b` 插到 `w:sz` 之后 |
| 表格不溢出 | 每表 `tblInd + Σ列宽 ≤ 版心twips` | 表宽按满版心设、`tblInd` 又没归零 |
| 表格列宽均衡 | 长文本列 ≥ 60% 表宽，短列 ≤ 20% | 直接用默认等分列宽 |
| 下划线/框线可打印 | 需要打印可见的线来自 `tcBorders`，不是段末空格下划线、也不是 run 的 `w:u` | 用空格下划线凑，Word 打印时被裁；用文字下划线，题名折行就露馅 |
| 混合括号 | 默认档 = 0（只报同一对括号一半全角一半半角）；`--strict` 再报「全角括号包纯 ASCII」这类风格项。`counts.mixed_paren` 与 `samples.mixed_paren` **现在同档取证**，两者不一致就是 bug | 全局替换括号把代码和函数名改了；或把风格项当 bug 追 |
| 双标点 | 。。，， 等 = 0 | 自己插句子、补图引用后最容易出现 |
| 图表被正文引用 | 正文图 `uncited` = 0；**附录图（`图A.x`）不要求逐张引用**，只计数 | 逐张倒着定位会挂到上一条图注；把附录图也要求逐引 → 假红 |
| 未识别形态 | `unrecognized.count` = 0 | 换一种编号/表注/文本框就读不到，工具不报错 |
| 残留占位 | 全文档 `w:t` 扫 `{{token}}` 计数 = 0（含文本框、脚注、尾注、批注） | 只扫 `d.paragraphs`，文本框漏掉 |
| 代码与源程序一致 | 逐字比对备份，差异 = 0 | 正文描述的协议名与代码里的不一致 |
| 包完整性 | zip 无损坏部件、节数与交付前一致 | Word 另存后分节变了却没复验 |
| 字数 | 必须声明口径，并写「用哪条命令复算」：正文各章相加汉字 / `hanzi_body`（含附录说明与参考文献）/ `hanzi_all` / Word 字数统计，四者互不相等 | 三个口径混着用，来回返工 |
| 指针自检 | grep 一遍章节引用与「见正文」，逐条确认目标存在 | 改稿后指针悬空 |

## 封面几何：唯一必须渲图判的一项（判据已量化）

声明层只能判「有没有线」，判不了「线齐不齐」。做法固定三步：

```
# 1) 渲第 1 页：优先 Word 自己导出（与打印一致，仅 Windows + 桌面版 Word）
pwsh -File scripts/word_pagepng.ps1 -Path 成品.docx -Pages 1 -OutDir <新建目录>
# 降级（非 Windows / 受限沙箱无 COM）：docwk.py render 自动走 ②Kit（DOC_WORK_KIT_CLI）或 ③系统 LibreOffice（DOC_WORK_SOFFICE），打印 CHANNEL=kit|lo
python scripts/docwk.py render 成品.docx --out <新建目录> --pages 1
#    降级通道线宽/灰线可能与 Word 不同，但线的端点一致，判「齐不齐」仍可用
# 2) 量线
python scripts/layout_probe.py <新建目录>/page-0001.png --json
# 3) 判据：同一组填空线（值列下框线）必须 x0 相同、x1 相同
```

同一份整册文档两版产物的对照（**示例值**，按你机器实测为准——只有「同不同」是判据，绝对像素值不是）：

| 版本 | `hlines` 的 x0 | x1 | 线长 |
|---|---|---|---|
| 表格 + 值单元格下框线（正确） | **全部 477 px** | **全部 872 px** | 全部 69.8 mm |
| 文字下划线 / 制表位前导（被否那版） | 799 / 550 / 520 / 580 …（各不相同） | 1043 / 1049（不一致） | 43.2 / 88.2 / 93.5 mm（长短不一） |

判红条件：同组线 x0 或 x1 的不一致数 > 0。这就是「下划线搞得好不好」的可量化形态。

## 渲染配额（硬约束）
默认 0 页；**有封面的文档必渲第 1 页**（判线端对齐，见上节）；其余只在版式风险点渲 1-2 页；同一改动不重复渲；一次出齐相关页再读图，读图只在拿到新图时用。Kit／LibreOffice 与 Word 的行网格换算有差，像素级差异别当 bug 追，如实写进交付说明（例如 Word 打开后正文可能整体挪一页左右，目录若是字面文本需手改那几个数字）。

## 回归用例（改过任何断言脚本后先跑这几组：一绿、两红、不崩，再加名册）

| 用例 | 用什么 | 期望 |
|---|---|---|
| 绿 | `python scripts/docwk.py selftest` 的自造正样本 | 全部 PASS |
| 红（声明层） | 自造负样本（`firstLineChars=20000` / `tblInd`+超宽列 / 两值矛盾） | 对应不变式变红，退出码 1 |
| 红（渲染层） | 任一「声明层全绿」但封面线端点不齐的版本（自己上一版即可） | **声明层必须绿**（这正是它存在的意义），渲图后 `layout_probe` 的 `hlines` 端点不齐 → 红 |
| 名册回归 | 仓库 `fixtures/` 里的边界样本（判据矩阵 `scripts/regress_manifest.json`） | 跑 `python scripts/docwk.py regress --full` 期望全绿（缺依赖的格报跳过，不判红） |
| 自己那份的回归 | 你自己 `<任务档案目录>` 里留的样件与本仓库无关 | 跑 `python scripts/docwk.py check 样件.docx --expect spec.json` 期望全绿 |

口径变化（2026-11-06）：封面必备字段不再内置在脚本里——内置过一套六个字段，等于把某个模板的习惯写进通用技能，别的模板一律误报。现在只**识别**「标签：」形态（NOTE），**要求哪些字段**由档案的 `spec.json` / `--expect` 说了算。
