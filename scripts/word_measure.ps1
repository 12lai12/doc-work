<#
.SYNOPSIS
  用 Word 实测分页与版式事实（总页数、指定段落所在页、封面标题是否折行、首页页脚是否为空、表格列宽）。

.DESCRIPTION
  目录页码、分页位置只能以 Word 实测为准——LibreOffice 的行网格与 Word 不同，
  按 LO 估算回填的目录页码会错（实测差过 1 页）。本脚本走 Word COM，
  先 Repaginate 再读 Information(3)（wdActiveEndPageNumber）。

  前提：本机装了 Word；被打开的文件是副本（Word 打开不 Save 不会改文件）。

.EXAMPLE
  pwsh -File word_measure.ps1 -Path sample.docx
  pwsh -File word_measure.ps1 -Path sample.docx -Keys "一、","二、","参考文献","附录"
#>
param(
  [Parameter(Mandatory=$true)][Alias('InputFile','File')][string]$Path,
  [string[]]$Keys = @("一、","二、","三、","四、","五、","六、","七、","八、","九、","十、","致谢","参考文献","附录","内容提要","关键词"),
  # 封面判定前缀：默认只留通用词；模板有专门字段（学院/班级/署名等）时用 -CoverPrefix 传进来
[string[]]$CoverPrefix = @("题目：","姓名：","指导教师：","完成时间：","日期：")
)
$ErrorActionPreference = 'Stop'

function Stop-GhostOfficeProcess([string]$name) {
  # 只收拾没有主窗口的残留实例（脚本崩了留下的僵尸）；有窗口＝你自己正开着文档，绝不代你关
  # 僵尸＝无主窗口，或窗口标题只是应用壳（"Microsoft Word"/"Word"/"Excel"/"PowerPoint"＝没打开任何文档）。
  # 真开着文档的窗口标题必带「 - 」，一个不碰。只判空标题不够：被半路杀掉的自动化实例常留一个壳窗口，
  # 它占住 Office 的单实例语义，让后续 New-Object 挂到超时——2026-12-15 满档名册的假 SKIP 就是这么来的。
  $g = @(Get-Process $name -ErrorAction SilentlyContinue | Where-Object {
    [string]::IsNullOrWhiteSpace($_.MainWindowTitle) -or
    ($_.MainWindowTitle -notmatch ' - ' -and $_.MainWindowTitle -match '^(?i)(Microsoft )?(Word|Excel|PowerPoint)$')
  })
  if ($g.Count -gt 0) { [Console]::Error.WriteLine("GHOST_CLEAN=" + $name + " x" + $g.Count); $g | Stop-Process -Force -ErrorAction SilentlyContinue }  # stdout 只留契约数据：诊断走 stderr（2026-12-15 外部评测 P1-3，照 xlsx_recalc.ps1 的收口写法）
}

# 模型常把键包进引号再传数组（实测会把键包进引号再传数组），剥掉，防目录核对静默 miss
$Keys = @($Keys | ForEach-Object { ("$_") -replace '^[“”"]+', '' -replace '[“”"]+$', '' })
$CoverPrefix = @($CoverPrefix | ForEach-Object { ("$_") -replace '^[“”"]+', '' -replace '[“”"]+$', '' })
if (-not (Test-Path -LiteralPath $Path)) { Write-Output "找不到文件: $Path"; exit 2 }
$abs = (Resolve-Path -LiteralPath $Path).Path
# 残留 Word 进程会锁文件、也会让 Open 卡住（后加）
Stop-GhostOfficeProcess WINWORD
Start-Sleep -Milliseconds 300
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
$doc = $null
try {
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
  Stop-GhostOfficeProcess WINWORD
}
if ($pages -le 0) { Write-Output "PAGES 读数异常，别据此回填目录"; exit 3 }
