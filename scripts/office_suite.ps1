<#
.SYNOPSIS
  Office 套件适配层：把「微软 Office COM」与「WPS COM」的差异收在一处，供量测类脚本共用。

.DESCRIPTION
  2026-12-16 WPS 适配。原先 word_pagepng / word_measure / xlsx_recalc / pptx_measure 各自硬编码
  Word.Application 一类 ProgID 与 WINWORD 一类进程名，纯 WPS 机器上四条通道（版式/页码/重算/溢出）
  全判不可用，只能退到 LibreOffice 估算。实测推翻了旧文档「别拿 WPS 当 Word 用」的判法，但两侧
  并不等价，差异集中在四处，统一在这里判一次，调用方只按结果分支、不各自猜：

    1. ProgID：WPS 是 KWPS / KET / KWPP。12.1 上 ET.Application 与 WPP.Application 压根没注册
       （旧文档写的正是这两个错名），保留为次选只为兼容更早版本。
    2. 进程名：wps / et / wpp。而且 WPS 常驻多个「无窗口」实例（实测一台机上 6 个：托盘驻留、
       云同步、半退的会话都会留），沿用微软族那条「空标题即僵尸、按进程名收拾」的判据，
       等于替用户关掉他正在编辑的文档。所以 WPS 族一律只按本次新增 PID 收尾，无回执就什么都不杀。
    3. 隐藏窗口：KWPP 写 Visible 直接抛「Unexpected HRESULT has been returned from a call to a
       COM component」（本机与社区 2026-09-28 真机报告同结论），改判 WindowState=2；实测置 2 后
       开文档零可见窗口。注意 KWPS/KET 的 Visible 是好的，别一并禁掉——那是白丢静默能力。
    4. 归属判别：只装 WPS 的机器上 Word.Application 可能被 WPS 顶替，所以 ProgID 名字不是证据，
       必须比 CLSID 全长。**KWPS 的 CLSID 与 Word 同样以 000209ff 开头**（只差后缀），
       前缀判等会漏，一定要整串比。

  可用性判据的取舍（与社区做法的分歧点，写清楚免得后人改回去）：
    社区有做法要求跟完 ProgID→CLSID→LocalServer32→exe 存在整条链才算可用。实测反驳其中一半：
    WPS 的 LocalServer32 在 HKCR / HKCU / HKLM / WOW6432Node 四个视图里全都查不到，
    但 KWPS/KET/KWPP 都能正常激活干活。所以这里把「链」降级为诊断信息，**激活成功才是判据**；
    CLSID 读不到或为零值 GUID（{00000000-…}）仍单独报出来——那是 WPS 个人版静默自动更新写坏
    注册的特征（报 80040154），提示修 WPS 而不是提示装 Office。
#>

$script:MS_CLSID_MAP = @{
  'Word.Application'       = '{000209ff-0000-0000-c000-000000000046}'
  'Excel.Application'      = '{00024500-0000-0000-c000-000000000046}'
  'PowerPoint.Application' = '{91493441-5a91-11cf-8700-00aa0060263b}'
}

# 每个角色一组候选 ProgID：微软在前，WPS 在后（auto 解析顺序＝微软优先）
$script:OFFERED = @{
  word  = @('Word.Application', 'KWPS.Application', 'WPS.Application')
  excel = @('Excel.Application', 'KET.Application', 'ET.Application')
  ppt   = @('PowerPoint.Application', 'KWPP.Application', 'WPP.Application')
}

$script:ZERO_CLSID = '{00000000-0000-0000-0000-000000000000}'

function Get-OfficeClsid([string]$ProgId) {
  # 六个视图都走一遍：32 位 WPS 配 64 位 PowerShell 时，常只写在 Wow6432Node 下
  $roots = @('Registry::HKEY_CLASSES_ROOT', 'Registry::HKEY_CURRENT_USER\Software\Classes',
             'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Classes',
             'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Classes')
  foreach ($r in $roots) {
    $c = (Get-ItemProperty "$r\$ProgId\CLSID" -ErrorAction SilentlyContinue).'(default)'
    if ($c) { return $c.ToLowerInvariant() }
  }
  return $null
}

function Get-OfficeFamily([string]$ProgId) {
  # 归属只认 CLSID：微软 ProgID 的 CLSID 不在已知表里，说明它被 WPS 顶替（只装 WPS 的机器常见）
  if ($MS_CLSID_MAP.Keys -contains $ProgId) {
    $c = Get-OfficeClsid $ProgId
    if (-not $c) { return 'ms' }        # 读不到 CLSID 时不武断，按微软处理，起进程再验
    if ($c -eq $ZERO_CLSID) { return 'broken' }   # 注册链被写坏，激活必失败
    if ($c -eq $MS_CLSID_MAP[$ProgId]) { return 'ms' }
    return 'wps'
  }
  return 'wps'
}

function Resolve-OfficeTarget {
  <# 定出这次用哪个 COM 入口，返回带 ProgId/Role/Family/Proc/Shell 的对象；一个都没有返回 $null。
     -App auto 走「微软优先、缺则退 WPS」；-App 指名 ProgID 就照用（归属仍按 CLSID 判）。 #>
  param(
    [Parameter(Mandatory=$true)][ValidateSet('word','excel','ppt')][string]$Role,
    [string]$App = 'auto'
  )
  if ($App -and $App -ne 'auto') { $cands = @($App) } else { $cands = $OFFERED[$Role] }
  foreach ($p in $cands) {
    $clsid = Get-OfficeClsid $p
    if (-not $clsid -and -not (Test-Path "Registry::HKEY_CLASSES_ROOT\$p")) { continue }
    $fam = Get-OfficeFamily $p
    if ($fam -eq 'broken') {
      [Console]::Error.WriteLine("OFFICE_BROKEN=$p CLSID 为零值：COM 注册链已损坏（WPS 自动更新写坏的典型形态），修 WPS 安装而非装 Office")
      continue
    }
    $proc = ''; $shell = ''
    if ($Role -eq 'word') {
      if ($fam -eq 'wps') { $proc = 'wps'; $shell = '^(?i)(WPS Office|WPS)$' } else { $proc = 'WINWORD'; $shell = '^(?i)(Microsoft )?Word$' }
    } elseif ($Role -eq 'excel') {
      if ($fam -eq 'wps') { $proc = 'et'; $shell = '^(?i)(WPS Office|WPS 表格|ET)$' } else { $proc = 'EXCEL'; $shell = '^(?i)(Microsoft )?Excel$' }
    } else {
      if ($fam -eq 'wps') { $proc = 'wpp'; $shell = '^(?i)(WPS Office|WPS 演示)$' } else { $proc = 'POWERPNT'; $shell = '^(?i)(Microsoft )?PowerPoint$' }
    }
    return [pscustomobject]@{ ProgId = $p; Role = $Role; Family = $fam; Proc = $proc; Shell = $shell; Clsid = $clsid }
  }
  return $null
}

function Get-OfficePids($Target) {
  @(Get-Process -Name $Target.Proc -ErrorAction SilentlyContinue | ForEach-Object { [int]$_.Id })
}

function New-OfficeApp {
  <# 起 COM 并按族别静默化。setter 失败一律只记 NOTE 不抛——能不能干活由调用方的业务调用说话。
     返回 @{ App = 应用对象; Visible = 是否真的静默成功 }。Visible=$false 时调用方应先告知用户
     「办公软件会弹一下窗，跑完自己关」，再决定要不要继续（WPS 演示组件的已知形态）。 #>
  param($Target, [string]$PidFile = '')
  $pre = @(Get-OfficePids $Target)
  $app = New-Object -ComObject $Target.ProgId
  if ($null -eq $app) { throw ("New-Object " + $Target.ProgId + " 返回空") }
  Register-OfficePid -Target $Target -Pre $pre -PidFile $PidFile
  $quiet = $true
  try { $app.AutomationSecurity = 3 } catch { [Console]::Error.WriteLine('NOTE_AUTOMATIONSECURITY=n') }
  if ($Target.Role -eq 'ppt' -and $Target.Family -eq 'wps') {
    # 禁写 Visible（实测抛 HRESULT），只走 WindowState=2
    try { $app.WindowState = 2 } catch { $quiet = $false; [Console]::Error.WriteLine('NOTE_KWPP_VISIBLE=窗口会可见（KWPP 不支持静默）') }
  } else {
    try { $app.Visible = $false } catch { $quiet = $false; [Console]::Error.WriteLine('NOTE_VISIBLE=n') }
  }
  $alerts = 0
  if ($Target.Role -eq 'excel') { $alerts = $false }
  try { $app.DisplayAlerts = $alerts } catch { [Console]::Error.WriteLine('NOTE_ALERTS=n') }
  return [pscustomobject]@{ App = $app; Quiet = $quiet }
}

function Register-OfficePid {
  # 把本次**新增**的 PID 追加进回执（逗号分隔）。WPS 一次激活常起 2 个进程，必须按 PID 记账，
  # 不能事后按进程名反查——同名进程里混着用户自己开着的实例。
  param($Target, [int[]]$Pre, [string]$PidFile)
  if (-not $PidFile) { return }
  try {
    $now = @(Get-OfficePids $Target)
    $new = @($now | Where-Object { $Pre -notcontains [int]$_ })
    if ($new.Count -eq 0) { return }
    $old = @()
    if (Test-Path -LiteralPath $PidFile) {
      $raw = @((Get-Content -LiteralPath $PidFile -ErrorAction SilentlyContinue) -join ',')
      $old = @($raw -split ',' | Where-Object { $_ -match '^\s*\d+\s*$' } | ForEach-Object { [int]$_ })
    }
    $all = @(($old + $new) | Sort-Object -Unique)
    Set-Content -LiteralPath $PidFile -Value ($all -join ',') -Encoding ASCII
    [Console]::Error.WriteLine('OFFICE_NEWPID=' + $Target.Proc + ' x' + $new.Count)
  } catch { }
}

function Stop-OfficeGhost {
  <# 收尾。微软族沿用老判据（空标题、或标题只是应用壳＝没开任何文档 → 收拾）；
     WPS 族只收拾回执里本次新增且无主窗口的 PID；没有回执就一条都不杀，只报数。
     -Quiet：起进程前的预清理调用用（外部评测 P3：同一轮 GHOST_HOLD 打两次会让人以为起了两轮 Word）；
     行为不变，只是不打印。收工那次必须照打。 #>
  param($Target, [string]$PidFile = '', [switch]$Quiet)
  if (-not $Target) { return }
  if ($Target.Family -eq 'wps') {
    $ids = @()
    if ($PidFile -and (Test-Path -LiteralPath $PidFile)) {
      $raw = @((Get-Content -LiteralPath $PidFile -ErrorAction SilentlyContinue) -join ',')
      $ids = @($raw -split ',' | Where-Object { $_ -match '^\s*\d+\s*$' } | ForEach-Object { [int]$_ })
    }
    if ($ids.Count -eq 0) {
      $n = @(Get-Process -Name $Target.Proc -ErrorAction SilentlyContinue).Count
      if ($n -gt 0 -and -not $Quiet) { [Console]::Error.WriteLine('GHOST_HOLD=' + $Target.Proc + ' x' + $n + '（WPS 无 PID 回执，绝不按名收拾）') }
      return
    }
    # 判僵尸看 MainWindowHandle 而不是标题正则：窗口标题带中文、带文件名，正则脆；
    # 句柄为零＝这个进程当前没有主窗口，才是「自动化实例没退干净」的硬特征（dsh-office 同判据）。
    # 有句柄的（哪怕标题像壳）一律不碰——那可能是用户真开着的文档。
    $g = @(Get-Process -Id $ids -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 })
    if ($g.Count -gt 0) { if (-not $Quiet) { [Console]::Error.WriteLine('GHOST_CLEAN=' + $Target.Proc + ' x' + $g.Count) }; $g | Stop-Process -Force -ErrorAction SilentlyContinue }
    return
  }
  $g = @(Get-Process -Name $Target.Proc -ErrorAction SilentlyContinue | Where-Object {
    $_.MainWindowHandle -eq 0 -or
    ($_.MainWindowTitle -notmatch ' - ' -and $_.MainWindowTitle -match $Target.Shell)
  })
  if ($g.Count -gt 0) { [Console]::Error.WriteLine('GHOST_CLEAN=' + $Target.Proc + ' x' + $g.Count); $g | Stop-Process -Force -ErrorAction SilentlyContinue }
}