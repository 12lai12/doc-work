# 定标段 · 把模板量成规格表

服务于：定标段。唯一产物是 spec.json：数值，不是形容词。之后收口段的断言只对它比，别凭记忆填数。

## 怎么量
```
python scripts/docwk.py spec 模板.docx -o <任务档案目录>/spec.json     # 等价单脚本：python scripts/collect_spec.py 模板.docx -o spec.json
```
Windows 上 `python` 不在 PATH 时改用 `pwsh -File scripts/docwk.ps1 spec 模板.docx -o <任务档案目录>/spec.json`。产物写到**你自己的** `<任务档案目录>`，本仓库不代管任务产物。
真值来源优先级：模板原件 > 已按模板重做的成品。原件是 .doc 而库读不了时，先转成 docx 再量：`soffice --headless --convert-to docx 原件.docx --outdir <任务目录>`（`soffice` 路径可用 `DOC_WORK_SOFFICE` 指定），或 Kit `convert --input 原件.doc --output 原件.docx`（`DOC_WORK_KIT_CLI`）；两条都没有就用 Word COM 另存，或干脆把「用哪个文件当基准」写进档案，别含糊。

## 字段
| 字段 | 含义 |
|---|---|
| `heading.l1` / `l2` | 按 `outlineLvl` 0/1 归级的标题：数量、字号、eastAsia 字体、是否加粗 |
| `body` | 正文众数：字号、`line`/`lineRule`、`firstLineChars`、`eastAsia`；`code_paras` 是识别出的代码段数 |
| `caption` | 图注表注：数量、字号、对齐 |
| `toc` | 目录条目数、字号、`leader`、行距、右制表位位置 |
| `sect` | 各节 `w:pgNumType@w:start`（null = 未重启编号） |
| `page_field_parts` | PAGE 域所在部件名（应只有指定页脚） |
| `outline_missing` | 疑似标题但缺 `outlineLvl` 的段索引（收口段要求 = 0） |
| `ppr_order_bad` | `w:pPr` 子元素乱序的段索引 |
| `counts` | `hanzi_body` / `hanzi_all` / `mixed_paren` / `double_punct`；**对外报数字前先声明用哪个口径**（`hanzi_body` 含附录说明与参考文献条目，不等于「正文各章相加」） |
| `figures` | `captions` 全部图注号、`cited` 正文引用到的号、`uncited` 差集（**只算正文图**）、`appendix_figures` 附录图张数（`图A.x`，不要求逐张引用） |
| `cover` | 封面这一个面：`detected` 是否检测到、`fields_missing` 规格表要求的必备字段缺哪些（清单由你的 spec 定，脚本不内置）、`line_style` 填空线实现（`border` 单元格下框线 / `underline` 文字下划线 / `none`）。**线齐不齐 XML 判不了，须渲图跑 `layout_probe.py` 看 `hlines` 的 x0/x1** |
| `unrecognized` | 零静默计数：`caption_like`（形态像图注却不被识别的段）+ `textboxes`（读不到的文本框容器），`count` 非 0 = 没报错只是没看见 |
| `samples` | 各类违规的前 6 条上下文，供人工确认判据本身有没有误报；**`samples.mixed_paren` 与 `counts.mixed_paren` 同档取证**（默认档只报一半全一半半；`--strict` 才追加「全角括号包 ASCII」这类风格项） |

## 归类的边界（先怀疑判据，再怀疑文档）
- 标题识别只认带 `outlineLvl` 的段；`outline_missing` 的辅助识别认「第N章/第N节」与 `N.N` 起头，封面日期行（含年/月/日）和以数字结尾的目录行不算标题（探针：跑完 spec 打 `heading.l1.count`，与你在 Word 里数的大纲条数对一遍）。
- 代码段识别有**两道闸**：汉字 ≥6 的段落、长度 >120 的段落，一律不判代码（量法：把 `code_paras` 与 `samples` 打出来数一遍。历史事故：旧口径曾把整批参考文献条目与附录说明误判成代码，字数因此少算几百——条数按你的文件实测）。剩下的才按特征（函数调用形态、括号不配平、`cv2`/`def`/`=` 等）判。别改成逐字符判断，会把 `（HSV阈值）` 这类正常中文括号判错。
- 目录行识别要求有右制表位且文本以数字结尾，否则封面那些用制表位下划线的填空行会被当成目录。
- 图注识别支持 `图3-1` 与 **`图A.1`（字母章号）**；不认识的编号形态不会静默跳过，而是进 `unrecognized.caption_like`（历史事故：旧口径下一批 `图A.x` 图注整批判成 0 张，`caption.count=0` 与 `uncited=0` 双双 PASS；张数按你的文件实测）。
- 任一判据给出的数字与肉眼所见冲突时，先打 `samples` 看前几条：多半是判据错，不是文档错。

## 冲突怎么记
模板自相矛盾（同名样式两套值、范本正文说明与实测字号不一致）→ 记进档案的「未定」栏并交用户定，别自己挑一套当标准（**`spec.json` 里没有 `conflicts` 字段**，那是档案的职责）。档案保留「已定」与「未定」两栏。
