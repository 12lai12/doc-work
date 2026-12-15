# docwk 启动器：python 不在 PATH 时（Windows 上直接敲 python 可能命中 Microsoft Store 占位）用它。
# 用法: pwsh -File scripts/docwk.ps1 <子命令> [参数…]
# 解释器候选: DOC_WORK_PYTHON → 宿主捆绑 python（DSH_HOME / USERPROFILE\.dsh）→ PATH 里的 python/python3/py
# 捆绑优先（2026-12-15 外部验收结论）：自带 runtime 预装核心库，而用户 PATH 上的系统 python 更可能是裸的——
# 旧序（PATH 在前）让裸解释器抢先命中，造成「装完插件还得自己 pip」的错觉。想用自己的解释器请显式设 DOC_WORK_PYTHON，它永远最优先。
$ErrorActionPreference = 'Stop'
$cands = @()
if ($env:DOC_WORK_PYTHON) { $cands += $env:DOC_WORK_PYTHON }
if ($env:DSH_HOME) { $cands += (Join-Path $env:DSH_HOME 'dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe') }
if ($env:USERPROFILE) { $cands += (Join-Path $env:USERPROFILE '.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe') }
foreach ($n in 'python', 'python3', 'py') {
  $g = Get-Command $n -ErrorAction SilentlyContinue
  if ($g) { $cands += $g.Source }
}

# Windows 的 python/python3 常常是 Microsoft Store 的 0 字节占位（App Execution Alias）：
# 文件存在、Test-Path 为真，一跑就把系统「设置/商店」页面拉起来。所以逐个验活——
# 必须能用 -c 执行、且版本 >=3.10 才算数。
$py = $null
$ver = ''
$skipped = @()
foreach ($c in ($cands | Where-Object { $_ -and (Test-Path -LiteralPath $_) })) {
  $v = ''
  try {
    # 防回潮：Windows PowerShell 5.1 传原生参数会切坏内层双引号（实测假报 NO_PYTHON）——这里的 python 片段只用单引号，外层用双引号。
    $v = (& $c -c "import sys;print('%d.%d' % sys.version_info[:2]);sys.exit(0 if sys.version_info >= (3,10) else 3)" 2>$null) | Out-String
  } catch { $v = '' }
  if ($LASTEXITCODE -eq 0 -and $v.Trim()) { $py = $c; $ver = $v.Trim(); break }
  $skipped += ($c + $(if ($v.Trim()) { ' (版本 ' + $v.Trim() + ')' } else { ' (不可执行，可能是商店占位)' }))
}
if (-not $py) {
  Write-Output 'NO_PYTHON: 没找到可用的 Python 3.10+——装一个并加进 PATH，或设 $env:DOC_WORK_PYTHON 指到解释器全路径'
  if ($skipped.Count) { Write-Output ('跳过的候选: ' + ($skipped -join '; ')) }
  exit 2
}
$env:PYTHONIOENCODING = 'utf-8'
# 2026-12-15 外部验收问题3：技能目录被 import 长 __pycache__（装出去的副本统计失真、升级时多一堆孤儿）——启动器统一禁写字节码
$env:PYTHONDONTWRITEBYTECODE = '1'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
Write-Output ('PY=' + $py + ' (' + $ver + ')')
& $py (Join-Path $PSScriptRoot 'docwk.py') @args
exit $LASTEXITCODE
