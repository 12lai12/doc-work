<#
.SYNOPSIS
  把 docx 的指定页按「Word 实际版式」导出成 PNG，并断言图数。

.DESCRIPTION
  直接让 LibreOffice 渲染 docx 会偏：无边框表格会被补画灰格线、0.75pt 细线会被
  渲染成浅灰、字体替代导致行网格不同。正确姿势是 Word 导出 PDF（版式由 Word 决定），
  再用 LibreOffice Kit 把 PDF 光栅化（PDF 只做像素化，不改版式）。

  修复过两处会静默出错的地方（历史坑 pitfalls §20）：
    1. -OutDir 传绝对路径曾被拼成 "工作区\绝对路径" → EINVAL；现在绝对/相对都认。
    2. PNG 数少于预期时曾退出 0（"渲染成功但没图"）；现在退出码 3。
  Kit 的 --pages 只认逗号列表（1,2,3）不认区间（1-2），本脚本内部已展开。

  退出码：0=全好；2=输入不存在；3=图数不足；4=Word/COM 不可用（受限沙箱，改走 Kit convert）

  2026-12-16 WPS 适配：-App auto（缺省）先试 Word.Application，本机没有或被 WPS 顶替时退到
  KWPS.Application；导 PDF 走 ExportAsFixedFormat(17)，实测 KWPS 与 Word 的 6 参调用签名一致、
  同一份文件导出的 PDF 字节数相同。走的是哪一侧由 SUITE= 行报出，调用方据此印 CHANNEL。

.EXAMPLE
  pwsh -File word_pagepng.ps1 -Path sample.docx -Pages 1,2 -OutDir <任务目录>\预览
  pwsh -File word_pagepng.ps1 -Path sample.docx -App KWPS.Application   # 只有 WPS 的机器
#>
param(
  [Parameter(Mandatory=$true)][string]$Path,
  [ValidateSet('auto', 'Word.Application', 'KWPS.Application', 'WPS.Application')][string]$App = 'auto',
  [string]$Pages = "1",
  [Parameter(Mandatory=$true)][string]$OutDir,
  [string]$NodeExe = "",
  [string]$LoCli = "",
  [string]$PyExe = "",
  [string]$PidFile = ""
)
$ErrorActionPreference = 'Stop'

# 套件适配层：微软 Office 与 WPS 在 ProgID／进程名／静默方式／僵尸判据上的差异全收在这里。
# 原先本脚本自带的 Stop-GhostOfficeProcess 已由它的 Stop-OfficeGhost 接管：微软族沿用同一条
# 判据（空标题或纯应用壳标题＝没开文档，可收拾），WPS 族改为只收拾本次新增 PID——WPS 常驻
# 多个无窗口的 wps.exe（托盘驻留、云同步、半退会话），照搬老判据等于替用户关文档。
. (Join-Path $PSScriptRoot 'office_suite.ps1')

if (-not (Test-Path -LiteralPath $Path)) { Write-Output "找不到文件: $Path"; exit 2 }

# 默认值不写死应用目录：优先取运行副本，取不到再退回应用目录
if (-not $NodeExe) {
  $c = @()
  if ($env:DOC_WORK_NODE) { $c += $env:DOC_WORK_NODE }
  if ($env:DSH_HOME) { $c += (Join-Path $env:DSH_HOME "dsh-runtimes\dsh-primary-runtime\dependencies\node\bin\node.exe") }
  if ($env:USERPROFILE) { $c += (Join-Path $env:USERPROFILE ".dsh\dsh-runtimes\dsh-primary-runtime\dependencies\node\bin\node.exe") }
  $g = Get-Command node -ErrorAction SilentlyContinue; if ($g) { $c += $g.Source }
  $NodeExe = $c | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
}
if (-not $LoCli) {
  $c = @()
  if ($env:DOC_WORK_KIT_CLI) { $c += $env:DOC_WORK_KIT_CLI }
  if ($env:DSH_HOME) { $c += (Join-Path $env:DSH_HOME "dsh-runtimes\dsh-primary-runtime\dependencies\node\node_modules\@deepseek-ai\libreoffice-kit\lib\cli.js") }
  if ($env:LOCALAPPDATA) { $c += (Get-ChildItem -Path $env:LOCALAPPDATA -Filter "DeepSeek*" -Directory -ErrorAction SilentlyContinue | ForEach-Object { Join-Path $_.FullName "resources\app.asar.unpacked\dsh\node_modules\@deepseek-ai\libreoffice-kit\lib\cli.js" }) }
  $LoCli = $c | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
}

$abs = (Resolve-Path -LiteralPath $Path).Path

# 展开页号：支持 1,2 / 1-3 / 1,4-6；Kit 只认逗号列表
$nums = @()
foreach ($seg in ($Pages -split ",")) {
  $s = $seg.Trim()
  if ($s -eq "") { continue }
  if ($s -match '^(\d+)-(\d+)$') { $nums += ([int]$Matches[1])..([int]$Matches[2]) }
  elseif ($s -match '^\d+$') { $nums += [int]$s }
  else { Write-Output "页号写法不认: $s（只支持 1,2 或 1-3）"; exit 2 }
}
$nums = @($nums | Sort-Object -Unique)
if ($nums.Count -eq 0) { $nums = @(1) }
$pageList = ($nums -join ",")
$expected = $nums.Count

# 输出目录：绝对/相对都认；Kit 要求目录不存在，先清掉
if ([System.IO.Path]::IsPathRooted($OutDir)) { $outAbs = [System.IO.Path]::GetFullPath($OutDir) }
else { $outAbs = [System.IO.Path]::GetFullPath((Join-Path (Get-Location).Path $OutDir)) }
if (Test-Path -LiteralPath $outAbs) { Remove-Item -Recurse -Force -LiteralPath $outAbs }

$Target = Resolve-OfficeTarget -Role word -App $App
if (-not $Target) { Write-Output "NO_WORD_COM: Word.Application 与 KWPS.Application 都没注册（本机既没微软 Word 也没 WPS 文字）"; exit 4 }
[Console]::Error.WriteLine("SUITE=" + $Target.Family + " PROGID=" + $Target.ProgId)
# 残留实例会锁文件、也会让 Open 卡住；WPS 族这一步只报数不杀（理由见适配层）
Stop-OfficeGhost -Target $Target -Quiet   # 起前预清理不出声（外部评测 P3）
Start-Sleep -Milliseconds 300

# 第 10 份外部评测 F1：中间 PDF 曾固定写 GetTempPath()——装了安全软件的机器上
# 「Office 向自身 %TEMP% 导 PDF」必挂死（九组对照 9/9 无一反例；Word 与 KWPS 同挂，
# 换盘换目录都挂，只要落点==TEMP）。落点改 DOC_WORK_TMP\pagepng，无则输出目录同级的旁挂目录；
# 一律不写 %TEMP%。EXPORT_TMP= 行给排查者一眼看清落点。
if ($env:DOC_WORK_TMP) { $tmpRoot = Join-Path $env:DOC_WORK_TMP 'pagepng' }
else { $tmpRoot = "$outAbs._tmp" }
New-Item -ItemType Directory -Force -Path $tmpRoot | Out-Null
$pdf = Join-Path $tmpRoot ("wp_" + [guid]::NewGuid().ToString("N") + ".pdf")
Write-Output ("EXPORT_TMP=" + $tmpRoot)
$w = $null; $doc = $null
try {
  $preIds = Get-OfficePids $Target
  # 新起进程的 PID 由适配层写进回执：调用方 300s 超时杀的是本进程，finally 来不及跑，
  # 只能靠这份回执按 PID 精确收尾（装机实测 P1-3 次生问题——遗留实例下次会被当幽灵误杀）。
  # WPS 一次激活常起 2 个进程，回执里是两个都记；$started.Quiet 为假说明没能静默。
  $started = New-OfficeApp -Target $Target -PidFile $PidFile
  $w = $started.App
  if (-not $started.Quiet) { [Console]::Error.WriteLine('NOTE_NOTQUIET=办公软件可能弹窗，跑完自动关') }
  $sw = [Diagnostics.Stopwatch]::StartNew()
  $doc = $w.Documents.Open($abs, $false, $true, $false)
  [Console]::Error.WriteLine('T_OPEN=' + $sw.ElapsedMilliseconds + 'ms'); $sw.Restart()
  $doc.Repaginate()
  $total = $doc.ComputeStatistics(2)
  [Console]::Error.WriteLine('T_REPAG=' + $sw.ElapsedMilliseconds + 'ms  PAGES=' + $total); $sw.Restart()
  $from = ($nums | Measure-Object -Minimum).Minimum
  $to = ($nums | Measure-Object -Maximum).Maximum
  if ($to -gt $total) { $to = $total }
  $doc.ExportAsFixedFormat($pdf, 17, $false, 0, 0, $from, $to)
  [Console]::Error.WriteLine('T_EXPORT=' + $sw.ElapsedMilliseconds + 'ms')
  Write-Output ("WORD_PAGES=" + $total + "  EXPORTED=" + $from + "-" + $to + "  WANT=" + $pageList)
}
catch {
  Write-Output ("WORD_COM_FAIL: " + $_.Exception.Message + " → 受限沙箱请改走 Kit render（见 references/environment.md）")
  Remove-Item -LiteralPath $pdf -Force -ErrorAction SilentlyContinue
  if ($tmpRoot -notlike ('*' + [IO.Path]::DirectorySeparatorChar + 'pagepng')) { Remove-Item -Recurse -Force -LiteralPath $tmpRoot -ErrorAction SilentlyContinue }
  exit 4
}
finally {
  if ($doc -ne $null) { try { $doc.Close($false) } catch {} }
  if ($w -ne $null) { try { $w.Quit() } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null } catch {} }
  Stop-OfficeGhost -Target $Target -PidFile $PidFile
}

# 页号超册页数：先裁掉再喂 Kit——Kit 对一个越界页号会整批失败（实测 PNG=0/3），
# 裁完按剩余页数断言，最后仍以退 3 收（超页是调用方对分页的误判，不许当成功）
$over = @($nums | Where-Object { $_ -gt $total })
if ($over.Count -gt 0) {
  $nums = @($nums | Where-Object { $_ -le $total })
  if ($nums.Count -eq 0) { Write-Output "要的页全部超界（文档共 $total 页）"; Remove-Item -LiteralPath $pdf -Force -ErrorAction SilentlyContinue; Remove-Item -Recurse -Force -LiteralPath $tmpRoot -ErrorAction SilentlyContinue; exit 3 }
  Write-Output ("OUT_OF_RANGE=" + ($over -join ",") + "（文档共 $total 页，以下按剩余页号执行）")
  $pageList = ($nums -join ","); $expected = $nums.Count
}

$raster = ''
if ($NodeExe -and $LoCli) {
  & $NodeExe $LoCli render --input $pdf --output-dir $outAbs --pages $pageList | Out-Null
  $kitExit = $LASTEXITCODE; $raster = 'kit'
} elseif ($PyExe -and (Test-Path -LiteralPath $PyExe)) {
  # 没有 Kit（非 DSH 环境）：用 PyMuPDF 光栅化 Word 导出的那份 PDF——版面仍是 Word 定的
  & $PyExe (Join-Path $PSScriptRoot 'pdf2png.py') $pdf --out $outAbs --pages $pageList
  $kitExit = $LASTEXITCODE; $raster = 'pymupdf'
} else {
  Write-Output 'NO_RASTERIZER: 既没有 Kit（DOC_WORK_KIT_CLI/DOC_WORK_NODE）也没传 -PyExe——PDF 已导出但渲不成图'
  Remove-Item -LiteralPath $pdf -Force -ErrorAction SilentlyContinue
  Remove-Item -Recurse -Force -LiteralPath $tmpRoot -ErrorAction SilentlyContinue
  exit 4
}
Write-Output ("RASTER=" + $raster)
Remove-Item -LiteralPath $pdf -Force -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force -LiteralPath $tmpRoot -ErrorAction SilentlyContinue

$imgs = @(Get-ChildItem -LiteralPath $outAbs -Filter "page-*.png" -ErrorAction SilentlyContinue)
Write-Output ("PNG=" + $imgs.Count + "/" + $expected + " -> " + $outAbs)
if ($kitExit -ne 0) { Write-Output ("RASTER_EXIT=" + $kitExit); exit 3 }
if ($imgs.Count -lt $expected) { Write-Output "PNG 数不足：Kit 渲了但没出全，别当成渲染成功"; exit 3 }
if ($over.Count -gt 0) { Write-Output "页号越界即退 3（图数是按裁后页数对的）"; exit 3 }
