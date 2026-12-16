<#
.SYNOPSIS
  用办公软件 COM 把文档另存成另一种格式——主要给 WPS 自有格式（.wps/.et/.dps）转成可继续编辑的
  Office 文档用，微软一侧同样能跑。

.DESCRIPTION
  2026-12-16 WPS 适配新增。CLI（kwpsconvert）没有「.wps→.docx」这类子命令，得靠 COM 另存。
  实测：KWPS.Documents.Open 只读打开 .wps 正常，SaveAs2 给码 16 出 docx、不给码按扩展名推断
  （存成 .wps 也一样），往返后页数 7／字数 484 与原件逐字一致。
  只读打开、绝不 Save 源文件；收尾只按本次新增 PID，WPS 族不按进程名收拾。

  退出码：0=成；2=输入不存在/角色判不出；4=COM 或另存失败
#>
param(
  [Parameter(Mandatory=$true)][string]$Path,
  [Parameter(Mandatory=$true)][string]$Out,
  [string]$App = 'auto',
  [int]$Format = -1
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'office_suite.ps1')

if (-not (Test-Path -LiteralPath $Path)) { Write-Output 'WPS_ERR 找不到输入文件'; exit 2 }
if (-not [System.IO.Path]::IsPathRooted($Out)) { $Out = Join-Path (Get-Location).Path $Out }
# 用 .NET 取扩展名：PS 5.1 里 Split-Path 的 -Extension 属于 Path 参数集，配 -LiteralPath 会报
# 「Parameter set cannot be resolved」——脚本要同时跑 5.1 与 pwsh，别踩这个组合
$ext = [System.IO.Path]::GetExtension($Out).ToLowerInvariant()
$role = switch ($ext) {
  '.docx' { 'word' } '.doc' { 'word' } '.wps' { 'word' } '.rtf' { 'word' } '.pdf' { 'word' }
  '.xlsx' { 'excel' } '.xlsm' { 'excel' } '.et' { 'excel' }
  '.pptx' { 'ppt' } '.dps' { 'ppt' }
  default { '' }
}
if (-not $role) { Write-Output ('WPS_ERR 从输出扩展名判不出目标格式: ' + $ext); exit 2 }
$tg = Resolve-OfficeTarget -Role $role -App $App
if (-not $tg) { Write-Output 'WPS_ERR 本机没有该角色的可用 COM（既没装微软也没装 WPS，或沙箱受限）'; exit 4 }
$pf = Join-Path ([IO.Path]::GetTempPath()) ('docwk_wpsconv_' + [Guid]::NewGuid().ToString('N') + '.txt')
$office = $null; $d = $null
try {
  $started = New-OfficeApp -Target $tg -PidFile $pf
  # 别把这个局部变量叫 $app：本脚本的参数是 [string]$App，PowerShell 变量名不区分大小写，
  # 而带类型的参数会保留类型约束——$app = COM 对象会被静默转成字符串，后面 $app.Documents 就是空引用。
  # （2026-12-16 实测踩到，排查花了几轮；下面统一用 $office）
  $office = $started.App
  $dir = [System.IO.Path]::GetDirectoryName($Out)   # 同 -Extension：PS 5.1 的 -Parent 也不在 LiteralPath 参数集里
  if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
  if (Test-Path -LiteralPath $Out) { Remove-Item -LiteralPath $Out -Force }
  $src = (Resolve-Path -LiteralPath $Path).Path
  if ($role -eq 'word') {
    $d = $office.Documents.Open($src, $false, $true)
    if ($Format -ge 0) { $d.SaveAs2($Out, $Format) } else { $d.SaveAs2($Out) }
  } elseif ($role -eq 'excel') {
    $d = $office.Workbooks.Open($src, 0, $true)
    if ($Format -ge 0) { $d.SaveAs($Out, $Format) } else { $d.SaveAs($Out) }
  } else {
    $d = $office.Presentations.Open($src, $true, $false, $false)
    if ($Format -ge 0) { $d.SaveAs($Out, $Format) } else { $d.SaveAs($Out) }
  }
  if (-not (Test-Path -LiteralPath $Out)) { Write-Output 'WPS_ERR 另存报成功但目标位置没有文件'; exit 4 }
  Write-Output ('WPS_OK progid=' + $tg.ProgId + ' family=' + $tg.Family + ' out=' + $Out + ' size=' + (Get-Item -LiteralPath $Out).Length)
  exit 0
} catch {
  Write-Output ('WPS_ERR ' + $_.Exception.Message)
  exit 4
} finally {
  if ($d -ne $null) { try { if ($role -eq 'ppt') { $d.Close() } else { $d.Close($(if ($role -eq 'word') { $false } else { 0 })) } } catch {} }
  if ($office -ne $null) { try { $office.Quit() } catch {}; try { [Runtime.InteropServices.Marshal]::ReleaseComObject($office) | Out-Null } catch {} }
  Stop-OfficeGhost -Target $tg -PidFile $pf
  Remove-Item -LiteralPath $pf -Force -ErrorAction SilentlyContinue
}