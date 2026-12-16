<#
.SYNOPSIS
  用 PowerPoint COM 量出「文字是否溢出」「形状是否越界」——不用渲图、不用看图。

.DESCRIPTION
  实测参考：二十来页的册子秒级量完。TextFrame2.TextRange.BoundHeight 是 PowerPoint
  自己排完版后的真实文字高度，比「渲成 PNG 再肉眼读」便宜两个数量级。
  输出一行 JSON；失败输出 {"error":"..."} 并退出 4（受限沙箱/没装 PowerPoint）。

  2026-12-16 WPS 适配：COM 入口交给 office_suite.ps1 解析——-App auto（缺省）先试
  PowerPoint.Application，本机没有或被 WPS 顶替时退到 KWPP.Application；走的是哪一侧由 stderr 的
  SUITE= 行报出。KWPP 写 Visible 直接抛 HRESULT（本机与社区真机同结论），适配层改判
  WindowState=2，实测置 2 后开文档零可见窗口、BoundHeight 照常可读。收尾不再按进程名收拾
  POWERPNT，改为只收拾 -PidFile 回执里本次新增且无主窗口的 PID。stdout 仍只有单行 JSON 契约。
#>
param(
  [Parameter(Mandatory=$true)][string]$Path,
  [double]$Tol = 2.0,
  [ValidateSet('auto', 'PowerPoint.Application', 'KWPP.Application', 'WPP.Application')][string]$App = 'auto',
  [string]$PidFile = ''
)
$ErrorActionPreference = 'Stop'

# 套件适配层：原先本脚本自带的 Stop-GhostOfficeProcess 已由它的 Stop-OfficeGhost 接管。
# 注意坑（PS 5.1）：局部变量不能与受类型约束的参数同名（$app 会被强制转成字符串），COM 对象一律叫 $office。
. (Join-Path $PSScriptRoot 'office_suite.ps1')

if (-not (Test-Path -LiteralPath $Path)) { Write-Output '{"error":"not found"}'; exit 2 }

$Target = Resolve-OfficeTarget -Role ppt -App $App
if (-not $Target) { Write-Output '{"error":"no_ppt_com：PowerPoint.Application 与 KWPP.Application 都没注册（本机既没微软 PowerPoint 也没 WPS 演示）"}'; exit 4 }
[Console]::Error.WriteLine('SUITE=' + $Target.Family + ' PROGID=' + $Target.ProgId)
Stop-OfficeGhost -Target $Target -Quiet   # 起前预清理不出声（外部评测 P3）
Start-Sleep -Milliseconds 250
$office=$null; $pres=$null
try {
  # 新起进程的 PID 由适配层写进 -PidFile 回执；$started.Quiet 为假说明没能静默（KWPP/PowerPoint 都可能）。
  $started = New-OfficeApp -Target $Target -PidFile $PidFile
  $office = $started.App
  if (-not $started.Quiet) { [Console]::Error.WriteLine('NOTE_NOTQUIET=演示软件窗口会可见，跑完自动关') }
  $pres = $office.Presentations.Open((Resolve-Path -LiteralPath $Path).Path, $true, $false, $false)
  $W = $pres.PageSetup.SlideWidth; $H = $pres.PageSetup.SlideHeight
  $rows=@(); $over=@(); $offs=@(); $n=0
  foreach ($s in $pres.Slides) {
    foreach ($sh in $s.Shapes) {
      $n++
      $hasText = ($sh.HasTextFrame -eq -1) -and ($sh.TextFrame.HasText -eq -1)
      $bound = $null
      if ($hasText) { try { $bound = [double]$sh.TextFrame2.TextRange.BoundHeight } catch { $bound = $null } }
      $r = [ordered]@{ slide=$s.SlideIndex; name=$sh.Name; h=[math]::Round($sh.Height,1); boundH=($(if($null -ne $bound){[math]::Round($bound,1)}else{$null})); chars=($(if($hasText){$sh.TextFrame.TextRange.Text.Length}else{0})) }
      if ($null -ne $bound -and $bound -gt ($sh.Height + $Tol)) { $over += $r }
      if ((($sh.Left + $sh.Width) -gt ($W + $Tol)) -or (($sh.Top + $sh.Height) -gt ($H + $Tol)) -or ($sh.Left -lt -$Tol) -or ($sh.Top -lt -$Tol)) {
        $r2 = [ordered]@{ slide=$s.SlideIndex; name=$sh.Name; right=[math]::Round(($sh.Left+$sh.Width),1); bottom=[math]::Round(($sh.Top+$sh.Height),1) }
        $offs += $r2
      }
    }
  }
  $res = [ordered]@{ slides=$pres.Slides.Count; slideW=[math]::Round($W,1); slideH=[math]::Round($H,1); shapes=$n;
                     overflow=$over; offslide=$offs }
  $pres.Close(); $office.Quit()
  $res | ConvertTo-Json -Depth 5 -Compress
} catch {
  Write-Output ('{"error":' + (ConvertTo-Json $_.Exception.Message) + '}')
  exit 4
} finally {
  if ($pres -ne $null) { try { $pres.Close() } catch {} }
  if ($office -ne $null) { try { $office.Quit() } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($office) | Out-Null } catch {} }
  # 收尾：微软族沿用老判据；WPS 族只收拾回执里本次新增且无主窗口的 PID，没有回执就什么都不杀
  Stop-OfficeGhost -Target $Target -PidFile $PidFile
}
