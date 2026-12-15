<#
.SYNOPSIS
  用 PowerPoint COM 量出「文字是否溢出」「形状是否越界」——不用渲图、不用看图。

.DESCRIPTION
  实测参考：二十来页的册子秒级量完。TextFrame2.TextRange.BoundHeight 是 PowerPoint
  自己排完版后的真实文字高度，比「渲成 PNG 再肉眼读」便宜两个数量级。
  输出一行 JSON；失败输出 {"error":"..."} 并退出 4（受限沙箱/没装 PowerPoint）。
#>
param([Parameter(Mandatory=$true)][string]$Path, [double]$Tol = 2.0)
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

if (-not (Test-Path -LiteralPath $Path)) { Write-Output '{"error":"not found"}'; exit 2 }
Stop-GhostOfficeProcess POWERPNT
Start-Sleep -Milliseconds 250
$app=$null; $pres=$null
try {
  $app = New-Object -ComObject PowerPoint.Application
  $pres = $app.Presentations.Open((Resolve-Path -LiteralPath $Path).Path, $true, $false, $false)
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
  $pres.Close(); $app.Quit()
  $res | ConvertTo-Json -Depth 5 -Compress
} catch {
  Write-Output ('{"error":' + (ConvertTo-Json $_.Exception.Message) + '}')
  exit 4
} finally {
  if ($pres -ne $null) { try { $pres.Close() } catch {} }
  if ($app -ne $null) { try { $app.Quit() } catch {}; try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch {} }
  Stop-GhostOfficeProcess POWERPNT
}
