<#
.SYNOPSIS
  用 Excel COM 重算整本工作簿并另存副本——用来判「公式缓存是不是旧值」。

.DESCRIPTION
  openpyxl 只能读缓存值；缓存旧了照样读到旧数。这里让 Excel 真算一遍再存副本，
  之后由 xlsx_check.py 对比「原缓存 vs 重算值」。不需要看图、不需要人眼。
  输出一行 JSON；COM 不可用退 4。

  2026-12-16 WPS 适配：COM 入口交给 office_suite.ps1 解析——-App auto（缺省）先试
  Excel.Application，本机没有或被 WPS 顶替时退到 KET.Application（12.1 上 ET.Application 未注册，
  保留只为兼容更老版本）；走的是哪一侧由 stderr 的 SUITE= 行报出。收尾不再按进程名收拾 EXCEL，
  改为只收拾 -PidFile 回执里本次新增且无主窗口的 PID。stdout 仍只有单行 JSON 契约。
#>
param(
  [Parameter(Mandatory=$true)][string]$Path,
  [Parameter(Mandatory=$true)][string]$Out,
  [ValidateSet('auto', 'Excel.Application', 'KET.Application', 'ET.Application')][string]$App = 'auto',
  [string]$PidFile = ''
)
$ErrorActionPreference = 'Stop'
# 缺陷A（2026-12-15 外部验收，P1）：相对 $Out 会被 Excel COM 按它自己的工作目录（Office 默认「文档」）解析，
# 产物落别处却报成功——静默假绿。先归一为绝对路径，保存后再断言落点。
if (-not [System.IO.Path]::IsPathRooted($Out)) { $Out = Join-Path (Get-Location).Path $Out }

# 套件适配层：原先本脚本自带的 Stop-GhostOfficeProcess 已由它的 Stop-OfficeGhost 接管。
# 注意坑（PS 5.1）：局部变量不能与受类型约束的参数同名（$app 会被强制转成字符串），COM 对象一律叫 $office。
. (Join-Path $PSScriptRoot 'office_suite.ps1')

if (-not (Test-Path -LiteralPath $Path)) { Write-Output '{"error":"not found"}'; exit 2 }

$Target = Resolve-OfficeTarget -Role excel -App $App
if (-not $Target) { Write-Output '{"error":"no_excel_com：Excel.Application 与 KET.Application 都没注册（本机既没微软 Excel 也没 WPS 表格）"}'; exit 4 }
[Console]::Error.WriteLine('SUITE=' + $Target.Family + ' PROGID=' + $Target.ProgId)
Stop-OfficeGhost -Target $Target -Quiet   # 起前预清理不出声（外部评测 P3）
Start-Sleep -Milliseconds 250
$office=$null; $wb=$null
try {
  # 新起进程的 PID 由适配层写进 -PidFile 回执；$started.Quiet 为假说明没能静默。
  $started = New-OfficeApp -Target $Target -PidFile $PidFile
  $office = $started.App
  if (-not $started.Quiet) { [Console]::Error.WriteLine('NOTE_NOTQUIET=办公软件可能弹窗，跑完自动关') }
  $wb = $office.Workbooks.Open((Resolve-Path -LiteralPath $Path).Path, 0, $true)
  $null = $office.CalculateFullRebuild()
  # 坑C：PS 5.1 里 Split-Path 的 -Parent/-LiteralPath 不同参数集，混用报「Parameter set cannot be resolved」，取目录用 .NET 静态方法
  $par = [System.IO.Path]::GetDirectoryName($Out)
  if ($par -and -not (Test-Path -LiteralPath $par)) { New-Item -ItemType Directory -Force -Path $par | Out-Null }
  if (Test-Path -LiteralPath $Out) { Remove-Item -LiteralPath $Out -Force }
  $wb.SaveAs($Out, 51)   # 51 = xlOpenXMLWorkbook (.xlsx)
  $wb.Close($false)
  $office.Quit()
  if (-not (Test-Path -LiteralPath $Out)) { Write-Output '{"error":"saveas-miss：报成功但目标位置没有文件"}'; exit 4 }
  Write-Output ('{"ok":true,"out":' + (ConvertTo-Json $Out) + '}')
} catch {
  Write-Output ('{"error":' + (ConvertTo-Json $_.Exception.Message) + '}')
  exit 4
} finally {
  if ($wb -ne $null) { try { $wb.Close($false) } catch {} }
  if ($office -ne $null) { try { $office.Quit() } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($office) | Out-Null } catch {} }
  # 收尾：微软族沿用老判据；WPS 族只收拾回执里本次新增且无主窗口的 PID，没有回执就什么都不杀
  Stop-OfficeGhost -Target $Target -PidFile $PidFile
}
