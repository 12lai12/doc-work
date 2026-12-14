# 格式附件 · Excel (.xlsx)

## 三条路

| 场景 | 走法 | 命令 |
|---|---|---|
| 只是读（看数、抽表、比对） | openpyxl 读值；**要公式结果就读 `data_only=True` 的缓存值** | `python scripts/docwk.py xlsx-spec IN.xlsx` |
| 改内容（填表、改格式、加图表） | openpyxl 写；**写完必须让 Excel 真算一遍再存**，否则别人打开是空白/旧值 | `python scripts/docwk.py xlsx-recalc OUT.xlsx 定稿.xlsx` |
| 收口核验 | 断言 + 重算对比（不渲图） | `python scripts/docwk.py xlsx-check IN.xlsx` |

## 重算纪律（Excel 最容易静默错的地方）

openpyxl 写公式时**只写公式串，不写缓存值**。结果：

- 别人用 Excel 打开会重算，看着正常；
- 用 openpyxl / pandas / 某些预览器打开读到的是 `None`——"数丢了"；
- 更隐蔽的是**缓存过期**：文件里存着旧结果，看着有数，其实是上月算的。

所以：**任何带公式的交付件，最后一步必须是 `xlsx-recalc`**（Excel COM `CalculateFullRebuild` 后另存），再用 `xlsx-check` 对比"原缓存 vs 重算值"，差值为 0 才算完。没有桌面版 Excel（非 Windows，或受限沙箱报 `80080005`）时：`docwk.py xlsx-check --no-com` 会把"缓存时效"降级成 NOTE 并明说没验，剩下的人工出路是在 Excel／LibreOffice 里手动全量重算（Excel `Ctrl+Alt+F9`、LibreOffice `Ctrl+Shift+F9`）后另存——**别用 `soffice --headless --convert-to` 当重算通道，它不刷新公式缓存**。
易变函数（`NOW/TODAY/RAND/RANDBETWEEN/OFFSET/INDIRECT`）会天然每次不同——判据里已识别，降级为 NOTE 而不是 FAIL。

## 判据（`python scripts/docwk.py xlsx-check` 打出来的那些）

| 判据 | 严重度 | 说明 |
|---|---|---|
| 错误值 | FAIL | `#REF!/#DIV/0!/#VALUE!/#NAME?/#N/A/#NULL!/#NUM!` 一处都不许留 |
| 公式都有缓存值 | FAIL | 有公式没结果＝别人打开是空白 |
| 重算后错误值 | FAIL | Excel 真算出来是错的（常见：文本参与运算、除零、引用已删行） |
| 缓存与重算一致 | FAIL | 有公式但缓存是旧值 |
| 文本未被列宽截断 | WARN | 文本长度 >1.5×列宽且右邻非空＝显示被截断 |
| 打印宽度不超页 | WARN | 列宽合计 vs 可打印宽度（按纸张/方向估） |
| usedRange 不虚胖 | WARN | 末尾大段空行空列（`max_row` 与实际有内容的最后一行差 >50） |
| 合并单元格 ≤20% | WARN | 大面积合并会让排序/筛选/透视全废 |
| 数字存成文本 | NOTE | 学号/编号属正常，别当错 |
| 图表/图片 | NOTE | 数量，供人对照 |

## 执行要点

- 列宽单位是"字符"，不是像素；判定截断要按**显示宽度**算（中文算 2）。
- 合并单元格写入要先 `merge` 再写左上角，其余格写不进。
- 图表用 openpyxl `BarChart/LineChart` + `Reference` 指向真实区域；**不要贴图片**（改不动、也过不了数）。
- 数据校验/条件格式在 `ws.data_validations` / `ws.conditional_formatting`，读改都要专门过一遍（不在 `iter_rows` 里）。
- 大表（>5 万格）别逐格 `cell()` 访问，用 `iter_rows(values_only=True)` 或整块 `ws['A1:D100']`。
- 交付新名，原表只读。

## 工具来源

| 能力 | 谁做的 | 位置 / 装法 |
|---|---|---|
| 读写结构/公式/图表 | openpyxl（示例版本 3.1.5，以你环境实测为准） | `python -m pip install openpyxl`；探针 `python -c "import openpyxl; print(openpyxl.__version__)"` |
| 真算一遍 + 另存 | Excel COM（`scripts/xlsx_recalc.ps1`，仅 Windows + 桌面版 Excel；版本以 `docwk.py doctor` 为准） | 不可用时降级为"人工在 Excel 里 `Ctrl+Alt+F9` 后另存"，并在交付说明写明这条没自动化 |
| xlsx→pdf/png（要给人看整页时） | LibreOffice Kit（`convert`）或系统 LibreOffice | `DOC_WORK_KIT_CLI` / `DOC_WORK_SOFFICE` |

**不要装**：`xlwings`/`pywin32`（我们已用 COM 脚本覆盖，装了就多一层版本耦合）；`pandas` 写 xlsx 会丢公式与样式（只用它读到内存做计算）。
