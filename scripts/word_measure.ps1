<#
.SYNOPSIS
  用 Word 实测分页与版式事实（总页数、指定段落所在页、封面标题是否折行、首页页脚是否为空、表格列宽）。

.DESCRIPTION
  目录页码、分页位置只能以 Word 实测为准——LibreOffice 的行网格与 Word 不同，
  按 LO 估算回填的目录页码会错（实测差过 1 页）。本脚本走 Word COM，
  先 Repaginate 再读 Information(3)（wdActiveEndPageNumber）。

  前提：本机装了 Word；被打开的文件是副本（Word 打开不 Save 不会改文件）。

  2026-12-16 WPS 适配：COM 入口交给 office_suite.ps1 解析——-App auto（缺省）先试
  Word.Application，本机没有或被 WPS 顶替时退到 KWPS.Application；走的是哪一侧由 stderr 的
  SUITE= 行报出。收尾不再按进程名收拾 WINWORD（WPS 常驻多个无窗口实例，照搬等于替用户关文档），
  改为只收拾 -PidFile 回执里本次新增且无主窗口的 PID。stdout 仍只有 PAGES=/TABLES=/PG= 等契约行。

.EXAMPLE
  pwsh -File word_measure.ps1 -Path sample.docx
  pwsh -File word_measure.ps1 -Path sample.docx -Keys "一、","二、","参考文献","附录"
  powershell -File word_measure.ps1 -Path sample.docx -App KWPS.Application -PidFile run.pids
#>
param(
  [Parameter(Mandatory=$true)][Alias('InputFile','File')][string]$Path,
  [ValidateSet('auto', 'Word.Application', 'KWPS.Application', 'WPS.Application')][string]$App = 'auto',
  [string[]]$Keys = @("一、","二、","三、","四、","五、","六、","七、","八、","九、","十、","致谢","参考文献","附录","内容提要","关键词"),
  # 封面判定前缀：默认只留通用词；模板有专门字段（学院/班级/署名等）时用 -CoverPrefix 传进来
[string[]]$CoverPrefix = @("题目：","姓名：","指导教师：","完成时间：","日期："),
  [string]$PidFile = ''
)
$ErrorActionPreference = 'Stop'

# 套件适配层：微软 Office 与 WPS 在 ProgID／进程名／静默方式／僵尸判据上的差异全收在这里。
# 原先本脚本自带的 Stop-GhostOfficeProcess 已由它的 Stop-OfficeGhost 接管（判据见适配层头注释）。
. (Join-Path $PSScriptRoot 'office_suite.ps1')

# 模型常把键包进引号再传数组（实测会把键包进引号再传数组），剥掉，防目录核对静默 miss
$Keys = @($Keys | ForEach-Object { ("$_") -replace '^[“”"]+', '' -replace '[“”"]+$', '' })
# 第 10 份外部评测 F2 连带：`docwk.py word-measure --keys "一、,二、"` 经 pwsh -File 绑定成
# 单元素数组（逗号原样留在串里），逐字 StartsWith 永不命中——别名 usage 承诺的逗号形态在此拆真。
$Keys = @($Keys | ForEach-Object { $_ -split ',' } | Where-Object { $_ -ne '' })
$CoverPrefix = @($CoverPrefix | ForEach-Object { ("$_") -replace '^[“”"]+', '' -replace '[“”"]+$', '' })
if (-not (Test-Path -LiteralPath $Path)) { Write-Output "找不到文件: $Path"; exit 2 }
$abs = (Resolve-Path -LiteralPath $Path).Path

$Target = Resolve-OfficeTarget -Role word -App $App
if (-not $Target) { [Console]::Error.WriteLine('NO_WORD_COM: Word.Application 与 KWPS.Application 都没注册（本机既没微软 Word 也没 WPS 文字）'); exit 4 }
[Console]::Error.WriteLine('SUITE=' + $Target.Family + ' PROGID=' + $Target.ProgId)
# 残留实例会锁文件、也会让 Open 卡住；WPS 族这一步只报数不杀（理由见适配层）
Stop-OfficeGhost -Target $Target -Quiet   # 起前预清理不出声（外部评测 P3：GHOST_HOLD 一轮打两次）
Start-Sleep -Milliseconds 300
$w = $null; $doc = $null
try {
  # 新起进程的 PID 由适配层写进 -PidFile 回执：调用方超时杀的是本进程时 finally 来不及跑，
  # 只能靠这份回执按 PID 精确收尾。$started.Quiet 为假说明没能静默（会弹窗，跑完自动关）。
  $started = New-OfficeApp -Target $Target -PidFile $PidFile
  $w = $started.App
  if (-not $started.Quiet) { [Console]::Error.WriteLine('NOTE_NOTQUIET=办公软件可能弹窗，跑完自动关') }
  $doc = $w.Documents.Open($abs, $false, $true, $false)
  $doc.Repaginate()
  $pages = $doc.ComputeStatistics(2)
  Write-Output ("PAGES=" + $pages)
  Write-Output ("TABLES=" + $doc.Tables.Count)
  Write-Output ("INLINE_SHAPES=" + $doc.InlineShapes.Count)
  Write-Output ("SECTIONS=" + $doc.Sections.Count)

  # 表格列宽（pt）
  for ($i = 1; $i -le $doc.Tables.Count; $i++) {
    $t = $doc.Tables.Item($i)
    try {
    $cw = @()
    for ($c = 1; $c -le $t.Columns.Count; $c++) { $cw += [math]::Round($t.Columns.Item($c).Width, 1) }
    Write-Output ("TABLE" + $i + "_COLS=" + ($cw -join "/"))
  } catch {
    # 合并/不等宽单元格的表，Columns 集合不可访问——表单类常态（复现过：表单类在此中断，
    # 后面键位/页脚段全没跑，exit 1 分不清是量不了还是 Word 坏了）。降级报 mixed，不拦路。
    Write-Output ("TABLE" + $i + "_COLS=mixed（合并/不等宽，COM 列宽不可读；要宽度就渲图跑 layout_probe）")
  }
  }

  # 页脚：默认页脚与首页页脚分别报（封面通常"首页页脚为空"而默认页脚有页码）
  $sec1 = $doc.Sections.Item(1)
  $defF = ($sec1.Footers.Item(1).Range.Text -replace '[\s\u0007]+','')
  Write-Output ("FOOTER_DEFAULT_EMPTY=" + [string]::IsNullOrWhiteSpace($defF))
  Write-Output ("DIFFERENT_FIRST_PAGE=" + $sec1.PageSetup.DifferentFirstPageHeaderFooter)
  if ($sec1.PageSetup.DifferentFirstPageHeaderFooter) {
    $firstF = ($sec1.Footers.Item(2).Range.Text -replace '[\s\u0007]+','')
    Write-Output ("FOOTER_FIRST_EMPTY=" + [string]::IsNullOrWhiteSpace($firstF))
  }

  # 指定前缀段落所在页 + 是否折行（首末字符行号）
  $n = $doc.Paragraphs.Count
  for ($i = 1; $i -le $n; $i++) {
    $p = $doc.Paragraphs.Item($i)
    $txt = ($p.Range.Text -replace '[\s\u0007]+',' ').Trim()
    if ($txt.Length -eq 0) { continue }
    $hit = $false
    foreach ($k in $Keys) { if ($txt.StartsWith($k)) { $hit = $true; break } }
    if (-not $hit) { continue }
    $pg = $p.Range.Information(3)
    Write-Output ("PG=$pg  " + $txt.Substring(0, [Math]::Min(34, $txt.Length)))
  }

  # 封面各字段是否折行
  foreach ($t in $doc.Tables) {
    foreach ($row in $t.Rows) {
      foreach ($cell in $row.Cells) {
        $txt = ($cell.Range.Text -replace '[\s\u0007]+','').Trim()
        if ($txt.Length -eq 0) { continue }
        $isCover = $false
        foreach ($k in $CoverPrefix) { if ($txt.StartsWith($k) -or $txt -match '^\d{4}\u5c4a') { $isCover = $true; break } }
        if (-not $isCover) { continue }
        $f = $cell.Range.Characters.First.Information(10)
        $l = $cell.Range.Characters.Last.Information(10)
        Write-Output ("CELL_LINES " + $txt.Substring(0,[Math]::Min(16,$txt.Length)) + " first=$f last=$l " + $(if ($f -eq $l) {'单行'} else {'折行'}))
      }
    }
  }
} finally {
  if ($doc -ne $null) { try { $doc.Close($false) } catch {} }
  if ($w -ne $null) { try { $w.Quit() } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null } catch {} }
  # 收尾：微软族沿用空标题/壳标题判据；WPS 族只收拾回执里本次新增且无主窗口的 PID
  Stop-OfficeGhost -Target $Target -PidFile $PidFile
}
if ($pages -le 0) { Write-Output "PAGES 读数异常，别据此回填目录"; exit 3 }
