param(
  [string]$Index = 'https://mirrors.aliyun.com/pypi/simple/',
  [string[]]$Packages,
  [switch]$Core,
  [switch]$DryRun,
  [switch]$Force
)
$ErrorActionPreference = 'Stop'
# setup_pdf.ps1 - doc-work 一键补齐依赖（零手动配置）
# 默认补 PDF 扩展档六库；-Core 改补核心档六包（python-docx/openpyxl/python-pptx/lxml/Pillow/pymupdf）；
# 显式传 -Packages 时以传入为准。解释器发现链与 docwk.ps1 同序：DOC_WORK_PYTHON → 宿主捆绑 → PATH（v0.1.4 起捆绑优先）。
# 1) 先探本机现成库（判据复用 docwk 自己的 _pylibs 解析：DOC_WORK_LIBS → 仓库 libs/ → 宿主工作区 工具/doc-pylibs）。
#    齐 → 直接过，不重复下载；仍要装进 user-site 加 -Force。
# 2) 缺才装：pip --user，镜像按 阿里→清华→默认 PyPI 依次回退（清华可能缺较新 wheel，实测 2026-12）。
if (-not $Packages) {
  if ($Core) { $Packages = @('python-docx', 'openpyxl', 'python-pptx', 'lxml', 'Pillow', 'pymupdf') }
  else      { $Packages = @('pymupdf', 'pdf2docx', 'pdfplumber', 'rapidocr', 'reportlab', 'docxtpl') }
}
$cands = @()
if ($env:DOC_WORK_PYTHON) { $cands += $env:DOC_WORK_PYTHON }
if ($env:DSH_HOME) { $cands += (Join-Path $env:DSH_HOME 'dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe') }
if ($env:USERPROFILE) { $cands += (Join-Path $env:USERPROFILE '.dsh\dsh-runtimes\dsh-primary-runtime\dependencies\python\python.exe') }
foreach ($n in 'python', 'python3', 'py') {
  $g = Get-Command $n -ErrorAction SilentlyContinue
  if ($g) { $cands += $g.Source }
}
$py = $null; $ver = ''
foreach ($c in ($cands | Where-Object { $_ -and (Test-Path -LiteralPath $_) })) {
  $v = ''
  try {
    # 防回潮：5.1 传原生参数会切坏内层双引号——python 片段只用单引号，外层双引号（同 docwk.ps1 验活片段）。
    $v = (& $c -c "import sys;print('%d.%d' % sys.version_info[:2]);sys.exit(0 if sys.version_info >= (3,10) else 3)" 2>$null) | Out-String
  } catch { $v = '' }
  if ($LASTEXITCODE -eq 0 -and $v.Trim()) { $py = $c; $ver = $v.Trim(); break }
}
if (-not $py) { Write-Output 'NO_PYTHON: 没找到可用的 Python 3.10+（商店占位不算）；可先跑 docwk.ps1 doctor 看它报什么'; exit 1 }
Write-Output ('INTERPRETER=' + $py + ' (Python ' + $ver + ')')

# ---- 预检：本机现成库（探针缺库退 3 属预期形态，不算出错）----
$probeArgs = @((Join-Path $PSScriptRoot 'setup_probe.py'))
if ($Core) { $probeArgs += '--core' }
$probeOut = (& $py $probeArgs 2>$null | Out-String)
$libsDir = ''; $have = @()
foreach ($ln in ($probeOut -split '\r?\n')) {
  if ($ln -match '^LIBSDIR=(.+)$') { $libsDir = $Matches[1] }
  if ($ln -match '^HAVE=(.+)$') { $have = @($Matches[1] -split ',' | Where-Object { $_ }) }
}
Write-Output ('PREFLIGHT_LIBSDIR=' + $libsDir)
Write-Output ('PREFLIGHT_HAVE=' + ($have -join ','))
if (-not $Force -and $have.Count -ge 6) {
  Write-Output 'ALLREADY=ok（六库现成可用，跳过下载；要装进 user-site 请加 -Force）'
  Write-Output ('DOCTOR_NEXT=pwsh -File ' + (Join-Path $PSScriptRoot 'docwk.ps1') + ' doctor')
  exit 0
}
if ($DryRun) { Write-Output 'DRY_RUN=1（将走安装路径）'; exit 0 }

# ---- 安装 ----
$usersite = (& $py -c 'import site;print(site.getusersitepackages())').Trim()
Write-Output ('USER_SITE=' + $usersite)
Write-Output ('PACKAGES=' + ($Packages -join ', '))
$tries = @($Index, 'https://mirrors.aliyun.com/pypi/simple/', 'https://pypi.tuna.tsinghua.edu.cn/simple/', '') | Where-Object { $_ -ne $null } | Select-Object -Unique
$rc = 1
foreach ($ix in $tries) {
  Write-Output ('TRY_INDEX=' + $(if ($ix) { $ix } else { '<默认 PyPI>' }))
  $pipArgs = @('-m', 'pip', 'install', '--user', '--no-warn-script-location')
  if ($ix) { $pipArgs += @('-i', $ix, '--trusted-host', ([uri]$ix).Host) }
  & $py @pipArgs @Packages
  $rc = $LASTEXITCODE
  if ($rc -eq 0) { break }
}
if ($rc -ne 0) { Write-Output ('PIP_FAIL=' + $rc + '（三源皆败：查网络/代理后重试，或按 requirements 手工 pip）'); exit 1 }

# ---- 复核：体积 + 逐模块 + doctor 指引 ----
# 注意：--size 是 setup_probe.py 的独立参数，别并进 Join-Path——v0.1.0 出厂时它就写在 Join-Path 里，DryRun 测不到这条路径。
$sizeOut = (& $py (Join-Path $PSScriptRoot 'setup_probe.py') '--size' 2>$null | Out-String)
foreach ($ln in ($sizeOut -split '\r?\n')) { if ($ln) { Write-Output $ln } }
$mods = @('fitz', 'pdf2docx', 'pdfplumber', 'reportlab', 'docxtpl', 'rapidocr')
if ($Core) { $mods = @('docx', 'openpyxl', 'pptx', 'lxml', 'PIL', 'fitz') }
foreach ($m in $mods) {
  $ok = $false
  & $py -c ("import " + $m) 2>$null | Out-Null
  if ($LASTEXITCODE -eq 0) { $ok = $true }
  if (-not $ok -and $m -eq 'rapidocr') { & $py -c 'import rapidocr_onnxruntime' 2>$null | Out-Null; if ($LASTEXITCODE -eq 0) { $ok = $true } }
  Write-Output ('IMPORT ' + $m + '=' + $(if ($ok) { 'ok' } else { 'MISS' }))
}
Write-Output ('DOCTOR_NEXT=pwsh -File ' + (Join-Path $PSScriptRoot 'docwk.ps1') + ' doctor')
