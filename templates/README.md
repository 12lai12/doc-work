# templates/ 只放「怎么套别人规定的模板」的方法与空白表单

不放任何一份具体文档的成品、生成器、内容源、规格数值——那些属于任务产物（写到你自己的 `<任务目录>`），
任务结束后要留的经验，落到你自己的 `<任务档案目录>`（含 spec.json 与 dossier.md），**本仓库不代管任务产物**（方法论见 `references/dossier.md`）。

> 所有命令都从仓库根（= skill 根）写起：`python scripts/docwk.py <子命令> …`；单脚本直接 `python scripts/fill_docx.py …`。Windows 上 `python` 不在 PATH 时改用 `pwsh -File scripts/docwk.ps1 <子命令> …`。

## 两条路线：填空 vs 整册生成

| 路线 | 什么时候 | 靠什么 |
|---|---|---|
| **填空改稿** | 模板自带样式体系（正文/标题样式、页码域、封面控件），只需换文字 | `python scripts/fill_docx.py 模板.docx PACKS.json 成品.docx --packs --dry-run`（`--packs` 在前置参数之后，顺序固定） |
| **整册生成** | 全文只有占位（XXXX、`{{token}}`）或压根没模板，无样式可依 | 你在 `<任务目录>` 写 builder → 目录页码留 `__PG__` 占位 → 转 PDF 取真实页码 → `toc-patch` 回填 → 断言 |

两条路线**共用同一份规格表**（`_spec-template.json` 的键）与**同一份档案骨架**（`_dossier-template.md` 七节，其中五节必备）；差别只在内容怎么进文件。

## 拿到一份「规定的模板」时，按这四步走

**第 1 步 判形态**（决定后续整条路）
- **填空改稿型**：模板自带完整样式体系（正文/标题样式、页码域、封面控件），只需换文字 → 走 `fill_docx.py --dry-run` → `--packs`。
- **空骨架型**：全文只有占位（XXXX、`{{token}}`），无样式可依 → 只能整册生成，生成器写在任务目录，流程见第 4 步。
  判据：`python scripts/docwk.py spec 模板.docx -o spec.json` 出来的 `heading.l1.count` 为 0 或 body 众数字号异常，基本就是空骨架。

**第 2 步 量规格**（只量版式，不量内容）
- `python scripts/docwk.py spec 模板.docx -o <任务档案目录>/spec.json`（等价单脚本 `python scripts/collect_spec.py …`），把它写进 `_spec-template.json` 的对应键——**键名与 `collect_spec.py` 输出一一对应，别删键**。
- 每个数值记出处：哪一段、哪一节 `sectPr`、哪个版式；模板自相矛盾的记进 dossier 的「未定」栏，交用户定，别自己挑一套。

**第 3 步 填档案**（复制 `_dossier-template.md`，五节都要有内容）
- 只写「已定 / 未定 + 出处 + 下一动作」，不写「我做了什么」。

**第 4 步 按形态落地**
- 填空改稿型：`fill_docx.py` 一次落盘 → `docwk.py spec` 复量 → `audit_docx.py` 对比 → 改动页按配额渲染 1~2 页。
- 空骨架型：`<任务目录>` 里写 builder（题名等从内容 JSON 读，别硬编码；内容包骨架见 `_pptx-content-sample.json` 那类结构）→ 目录页码留 `__PG__` 占位 →
  出整份 PDF：`soffice --headless --convert-to pdf --outdir <任务目录> 草稿.docx`（或 Kit `convert --input 草稿.docx --output 草稿.pdf`；路径见 `DOC_WORK_SOFFICE` / `DOC_WORK_KIT_CLI`）→ `python scripts/docwk.py toc-from-pdf 草稿.pdf pages.json` 取「标题→页码」→ `python scripts/docwk.py toc-patch 草稿.docx pages.json 成品.docx` 回填 →
  `python scripts/docwk.py check 成品.docx --expect spec.json` 断言（期望值表也放任务目录）。

## 两类模板都要过的收口
- `python scripts/ooxml_normalize.py 成品.docx --check` = 0（手写过 pPr/rPr/tblPr/tcPr 就必须跑）；
- `python scripts/verify_format.py 实测.json` 不带期望表也要 FAIL 0（不变式：outline 齐全、定序、括号/标点、图注被引用、PAGE 域唯一）；
- 目录页码只认实测（**优先 Word 类 COM**——`Word.Application` 或 WPS 的 `KWPS.Application`；两侧都没有或受限沙箱才用 PDF `/Outlines`）：`toc-from-pdf` → `toc-patch` 回填后，**把交付件再转一次 PDF、再读一次 Outlines，与目录里的数字逐条比**（判据＝逐条对上、无悬空条目；条数随文档而定，按你的件实测）；脚本里没有单独的 toc_verify，比对就靠这次重读；
- 交付说明里写清三条已知偏差：PDF 实测 vs Word 实测、渲染器差异（照 `render` 打印的 `CHANNEL=` 写）、模板未规定项取了什么值。