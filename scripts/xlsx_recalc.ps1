<#
.SYNOPSIS
  用 Excel COM 重算整本工作簿并另存副本——用来判「公式缓存是不是旧值」。

.DESCRIPTION
  openpyxl 只能读缓存值；缓存旧了照样读到旧数。这里让 Excel 真算一遍再存副本，
  之后由 xlsx_check.py 对比「原缓存 vs 重算值」。不需要看图、不需要人眼。
  输出一行 JSON；COM 不可用退 4。
#>
param([Parameter(Mandatory=$true)][string]$Path, [Parameter(Mandatory=$true)][string]$Out)
$ErrorActionPreference = 'Stop'
# 缺陷A（2026-12-15 外部验收，P1）：相对 $Out 会被 Excel COM 按它自己的工作目录（Office 默认「文档」）解析，
# 产物落别处却报成功——静默假绿。先归一为绝对路径，保存后再断言落点。
if (-not [System.IO.Path]::IsPathRooted($Out)) { $Out = Join-Path (Get-Location).Path $Out }

function Stop-GhostOfficeProcess([string]$name) {
  # 只收拾没有主窗口的残留实例（脚本崩了留下的僵尸）；有窗口＝你自己正开着文档，绝不代你关
  # 僵尸＝无主窗口，或窗口标题只是应用壳（"Microsoft Word"/"Word"/"Excel"/"PowerPoint"＝没打开任何文档）。
  # 真开着文档的窗口标题必带「 - 」，一个不碰。只判空标题不够：被半路杀掉的自动化实例常留一个壳窗口，
  # 它占住 Office 的单实例语义，让后续 New-Object 挂到超时——2026-12-15 满档名册的假 SKIP 就是这么来的。
  $g = @(Get-Process $name -ErrorAction SilentlyContinue | Where-Object {
    [string]::IsNullOrWhiteSpace($_.MainWindowTitle) -or
    ($_.MainWindowTitle -notmatch ' - ' -and $_.MainWindowTitle -match '^(?i)(Microsoft )?(Word|Excel|PowerPoint)$')
  })
  if ($g.Count -gt 0) { [Console]::Error.WriteLine("GHOST_CLEAN=" + $name + " x" + $g.Count); $g | Stop-Process -Force -ErrorAction SilentlyContinue }  # 缺陷B（2026-12-15）：诊断走 stderr，stdout 只留 JSON 契约行
}

if (-not (Test-Path -LiteralPath $Path)) { Write-Output '{"error":"not found"}'; exit 2 }
Stop-GhostOfficeProcess EXCEL
Start-Sleep -Milliseconds 250
$app=$null; $wb=$null
try {
  $app = New-Object -ComObject Excel.Application
  $app.Visible = $false
  $app.DisplayAlerts = $false
  $wb = $app.Workbooks.Open((Resolve-Path -LiteralPath $Path).Path, 0, $true)
  $null = $app.CalculateFullRebuild()
  $par = Split-Path -Parent $Out
  if ($par -and -not (Test-Path -LiteralPath $par)) { New-Item -ItemType Directory -Force -Path $par | Out-Null }
  if (Test-Path -LiteralPath $Out) { Remove-Item -LiteralPath $Out -Force }
  $wb.SaveAs($Out, 51)   # 51 = xlOpenXMLWorkbook (.xlsx)
  $wb.Close($false)
  $app.Quit()
  if (-not (Test-Path -LiteralPath $Out)) { Write-Output '{"error":"saveas-miss：报成功但目标位置没有文件"}'; exit 4 }
  Write-Output ('{"ok":true,"out":' + (ConvertTo-Json $Out) + '}')
} catch {
  Write-Output ('{"error":' + (ConvertTo-Json $_.Exception.Message) + '}')
  exit 4
} finally {
  if ($wb -ne $null) { try { $wb.Close($false) } catch {} }
  if ($app -ne $null) { try { $app.Quit() } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch {} }
  Stop-GhostOfficeProcess EXCEL
}
