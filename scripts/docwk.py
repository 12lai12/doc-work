# -*- coding: utf-8 -*-
r"""docwk —— doc-work 的总入口（一个命令代替一串命令）。

为什么有它：路由表让模型自己拼 collect_spec → verify_format → audit_docx 的顺序与参数，
历史上最常见的浪费就是参数顺序错、JSON 中转、以及"渲染通了但没出图还以为成了"。
这里把顺序、参数、退出码、通道降级全部固化。

子命令：
  spec  IN.docx [-o spec.json] [--strict]        量规格（含版心/表宽/缩进/未识别计数）
  check IN.docx [--expect spec.json] [--strict]  一条命令打完不变式（+可选期望值比对）
  fill IN.docx PACKS.json OUT.docx --packs --dry-run
                                                 按变更包逐段替换（--packs 位序固定末尾；先 dry-run 再落笔）
  normalize IN.docx [-o OUT.docx] [--check]      查/修 OOXML 子元素定序：缺省即修并落盘，--check 只查不写（--fix 是缺省的显式别名）
  render IN.docx --out 目录 [--pages 1,2] [--dpi 144]
                                                 Word 优先，COM 不可用自动降级 Kit（打印 CHANNEL=）
  toc-from-pdf X.pdf pages.json                  取 PDF 书签页码
  toc-patch IN.docx pages.json OUT.docx          回填 __PG__
  pdf IN.pdf -o 目录 [--libs DIR]                读原件三件套
  pdf-render IN.pdf --out 目录 [--pages 1,2]     PDF 出整页图（PyMuPDF 光栅化；docx 请走 render）
  ocr IN.pdf -o 目录 [--dpi 200] [--pages 1,2]     扫描件 OCR（rapidocr 常驻，文本级；版面/手写不保证）
  pptx-spec IN.pptx [-o spec.json]               盘模板：版式/占位符/字体/图片 DPI/每页密度
  pptx-check IN.pptx [--no-com]                  PPT 断言：空占位符/整册手画/溢出/越界/字体/DPI（默认不渲图）
  pptx-fill CONTENT.json OUT.pptx [--template T.pptx] [--dry-run]
                                                 按模板版式填页（占位符优先，不手画）
  pptx-render IN.pptx --out 目录 [--pages 1,3]   只渲指定页（先 pptx-check，别无脑逐页读图）
  xlsx-spec IN.xlsx [-o spec.json]               盘表：工作表/公式/错误值/图表/列宽/合并
  xlsx-check IN.xlsx [--no-com]                  Excel 断言：错误值/公式缓存/缓存过期/列宽截断（默认不渲图）
  xlsx-recalc IN.xlsx OUT.xlsx                   用 Excel COM 重算并另存（修"公式无缓存/缓存过期"）
   wps-convert IN [--to pdf|docx|xlsx|pptx|photo|wps|et|dps] [-o OUT] [--range 1-3]
                                                  WPS 自有格式与免 COM 的转换通道（2026-12-16 新增）

  word-measure IN.docx [--app PROGID] [--keys "一、,二、"]
                                                 Word/KWPS 实测页数与指定标题页码（转调 word_measure.ps1，自带 Bypass）
  pptx-measure IN.pptx [--app PROGID]            PowerPoint/KWPP 实测溢出/越界（转调 pptx_measure.ps1；单行 JSON）
  images REF.docx -o 目录 [--min-px N]           抽图 + 图注对照
  selftest                                       用生成样本验证断言真的会咬人
  lint [--skill 目录] [--scripts 目录] [--private]  技能自身守门（= skill_lint.py；参数原样透传）
  regress [--quick|--full] [--cell ID]             名册回归：历史翻车样本×判据矩阵（改 doc-work 必附输出）
  quick IN.pdf OUT.docx | quick IN.docx              轻档一键：判型→转换/探型→3 行收口（重任务禁用，见 §0 两档）
  setup [--core|--pdf]                 一键补依赖：--core 装核心档六包（含 pymupdf）；默认装 PDF 扩展档
  sweep [--home D] [--cache D] [--yes]  卸载清场：dry-run 列三处残留，--yes 删戳认主的（宿主不会自动清）

退出码：0 通过；1 断言失败；2 用法/输入错；3 渲染不出图；4 Word/COM 不可用（已尝试降级）；5 扫描件超范围（quick 判型）
"""
import os, sys, json, subprocess, tempfile, shutil
# 2026-12-15 外部验收问题3：顶层 import verify_format/docx_helpers 会在技能目录写 __pycache__——本进程起禁用字节码，
# 并写进环境让 run_capture 派生的子脚本进程（xlsx_check 等）一并继承，否则只挡住入口、子进程照污染。
sys.dont_write_bytecode = True
os.environ['PYTHONDONTWRITEBYTECODE'] = '1'
# 外部评测 P3：fitz 旧别名 shim 一 import 就吐 FutureWarning，混进 stdout 中部会干扰
# 「按行取契约字段」的下游解析——本进程静音该条，并让所有继承环境的子脚本一起静音（只点名 fitz，不误伤别的警告）。
import warnings
warnings.filterwarnings('ignore', message=r'The `fitz` API is deprecated.*', category=FutureWarning)
os.environ.setdefault('PYTHONWARNINGS', 'ignore:The `fitz` API is deprecated:FutureWarning:fitz')
import verify_format  # 顶层导入：它会在 import 时配置 stdout，别放在被重定向的作用域里
for _s in (sys.stdout, sys.stderr):
    try:
        _s.reconfigure(encoding='utf-8')
    except Exception:
        pass

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.normpath(os.path.join(HERE, '..'))
sys.path.insert(0, HERE)
PY = sys.executable


def _env_paths(name):
    """环境变量指定的路径（可多个，按系统路径分隔符拆开）。"""
    v = os.environ.get(name)
    return [x for x in v.split(os.pathsep) if x.strip()] if v else []


NODE_CANDIDATES = _env_paths('DOC_WORK_NODE')
KIT_CANDIDATES = _env_paths('DOC_WORK_KIT_CLI')
if os.environ.get('DSH_HOME'):
    h = os.environ['DSH_HOME']
    NODE_CANDIDATES.append(os.path.join(h, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'node', 'bin', 'node.exe'))
    KIT_CANDIDATES.append(os.path.join(h, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'node', 'node_modules',
                                       '@deepseek-ai', 'libreoffice-kit', 'lib', 'cli.js'))
if os.environ.get('USERPROFILE'):
    h = os.path.join(os.environ['USERPROFILE'], '.dsh')
    NODE_CANDIDATES.append(os.path.join(h, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'node', 'bin', 'node.exe'))
    KIT_CANDIDATES.append(os.path.join(h, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'node', 'node_modules',
                                       '@deepseek-ai', 'libreoffice-kit', 'lib', 'cli.js'))
NODE_CANDIDATES.append(shutil.which('node'))


def _ps_shell():
    r"""PowerShell 启动器解析：pwsh → powershell → SystemRoot 固定路径 → 'pwsh'。
    最后一级兜底是给「PATH 被剥空」的合成/恶劣环境用的（名册判据会模拟这种形态）：
    5.1 一定在 System32 下，找不到才算没壳。"""
    s = shutil.which('pwsh') or shutil.which('powershell')
    if s:
        return s
    sr = os.environ.get('SystemRoot')
    q = os.path.join(sr, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe') if sr else None
    return q if q and os.path.exists(q) else 'pwsh'


PS_SHELL = _ps_shell()   # 只有 5.1 的机器别硬要求 pwsh
# 子进程统一头（2026-12-15 装机实测 P1-1）：Windows 客户端 5.1 执行策略默认 Restricted，
# `-File` 起的子脚本一律被拦（running scripts is disabled），render/setup/selftest 全线假失败，
# 且 setup 把拦截误诊成网络。进程级 Bypass 是客户端合法常规做法，被组策略锁死时 setup 另有归因。
PS_HEAD = [PS_SHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass']

# 解释器候选，与启动器 docwk.ps1 同序（2026-12-15 外部评测 P1-4：口径不能只写在 .ps1 里）：
# DOC_WORK_PYTHON → 宿主捆绑 runtime → PATH。捆绑 runtime 预装核心库，PATH 上的系统 python 常是裸的。
PY_CANDIDATES = list(_env_paths('DOC_WORK_PYTHON'))
for _root in (os.environ.get('DSH_HOME'),
              os.path.join(os.environ['USERPROFILE'], '.dsh') if os.environ.get('USERPROFILE') else None):
    if _root:
        PY_CANDIDATES.append(os.path.join(_root, 'dsh-runtimes', 'dsh-primary-runtime', 'dependencies', 'python', 'python.exe'))
for _n in ('python', 'python3', 'py'):
    PY_CANDIDATES.append(shutil.which(_n))

# README 承诺「核心库皆自带」的那几把尺子；缺任一即视为解释器选错或依赖没装
CORE_MODULES = ('docx', 'pptx', 'openpyxl', 'pypdf')


def _has_core(exe):
    r"""候选解释器能不能跑核心库。商店占位（0 字节别名）与不可执行的直接淘汰——
    照 docwk.ps1 的验活口径，否则一次探测能把 Microsoft 设置页拉起来干等 60 秒。"""
    try:
        if os.path.getsize(exe) < 1024:
            return False
    except OSError:
        return False
    try:
        p = subprocess.run([exe, '-c', 'import docx, pptx, openpyxl, pypdf'],
                           capture_output=True, timeout=60)
        return p.returncode == 0
    except Exception:
        return False


def _ensure_interpreter():
    r"""直跑 docwk.py 时本解释器缺核心库 → 按候选序找一个齐库的重跑一次（外部评测 P1-4）。
    找不到就原样跑，让命令自己报缺库——绝不悄悄换解释器还不吭声。
    doctor / setup 不参与重解：前者要如实报「这台机器现在怎样」，后者要在用户点名的解释器上装库。"""
    # 标记只服务本进程一次，读到即摘：留在 os.environ 里会被子子孙孙继承（外部评测第五轮 N3——
    # 名册的裸 venv 步骤靠的就是那次重解，标记传下去格子就自红）。
    if os.environ.pop('DOC_WORK_REEXEC', None) or os.environ.get('DOC_WORK_LIBS'):
        return
    sub = sys.argv[1] if len(sys.argv) > 1 else ''
    if sub in ('', '-h', '--help', 'doctor', 'setup'):
        return
    try:
        import importlib.util as _u
        missing = [m for m in CORE_MODULES if _u.find_spec(m) is None]
    except Exception:
        return
    if not missing:
        return
    try:
        me = os.path.realpath(sys.executable or '')
    except Exception:
        me = sys.executable
    for c in PY_CANDIDATES:
        if not c or not os.path.exists(c):
            continue
        try:
            if os.path.realpath(c) == me:
                continue
        except Exception:
            continue
        if _has_core(c):
            print('[PY] 本解释器缺核心库 %s → 换 %s 重跑（与启动器同口径；设了 DOC_WORK_PYTHON 时只会走向它）' % (',' .join(missing), c))
            sys.stdout.flush()
            # 外部评测第五轮 N1/N2：Windows 上 os.execv 是另起进程而非替换映像——退码不回传
            # （FAIL 被擦成 rc=0），argv 靠拼命令行串（「有 空格.docx」被拆两段，且仍退 0）。
            # 改显式子进程：引号交给 subprocess、退码原样接回、标记只进这一个子进程的环境。
            _env = dict(os.environ)
            _env['DOC_WORK_REEXEC'] = '1'
            try:
                sys.exit(subprocess.call([c, os.path.abspath(__file__)] + sys.argv[1:], env=_env))
            except Exception as ee:
                print('[PY] 重解失败（%s），按原解释器继续' % ee)
            return


def _kit_glob_candidates():
    r"""DSH 桌面端自带 LibreOffice Kit 时，按常见安装位置推导（不写死盘符）。
    可用 DOC_WORK_KIT_CLI 直接指定；非 DSH 环境没有它也照常工作（走 Word / LibreOffice）。"""
    import glob
    roots = []
    for var in ('LOCALAPPDATA', 'PROGRAMFILES', 'PROGRAMFILES(X86)'):
        v = os.environ.get(var)
        if v:
            roots.append(v)
    roots += ['/Applications', os.path.expanduser('~/Applications')]
    if os.name == 'nt':
        # DSH 装在非系统盘是常态（实测装在 D:\deepseek 时环境变量根全落空）：补各盘根一层
        try:
            import string
            for d in [x + ':\\' for x in string.ascii_uppercase if os.path.isdir(x + ':\\')]:
                roots.append(d)
                for sub in ('Program Files', 'Program Files (x86)', 'Users'):
                    roots.append(os.path.join(d, sub))
        except Exception:
            pass
    out = []
    for r in roots:
        out += glob.glob(os.path.join(r, 'DeepSeek*', 'resources', 'app.asar.unpacked', 'dsh',
                                      'node_modules', '@deepseek-ai', 'libreoffice-kit', 'lib', 'cli.js'))
        out += glob.glob(os.path.join(r, 'DeepSeek*.app', 'Contents', 'Resources', 'app.asar.unpacked', 'dsh',
                                      'node_modules', '@deepseek-ai', 'libreoffice-kit', 'lib', 'cli.js'))
    return sorted(set(out))


KIT_CANDIDATES.extend(_kit_glob_candidates())


def _soffice():
    r"""系统 LibreOffice——没有 Word COM / Kit 时的通用降级通道。
    顺序：DOC_WORK_SOFFICE → PATH → 各平台常见安装位置；找不到返回 None。"""
    for p in _env_paths('DOC_WORK_SOFFICE'):
        if os.path.exists(p):
            return p
        w = shutil.which(p)
        if w:
            return w
    for name in ('soffice', 'soffice.exe', 'libreoffice'):
        w = shutil.which(name)
        if w:
            return w
    import glob
    pats = [os.path.join(os.environ.get('PROGRAMFILES', 'C:\\Program Files'), 'LibreOffice*', 'program', 'soffice.exe'),
            os.path.join(os.environ.get('PROGRAMFILES(X86)', 'C:\\Program Files (x86)'), 'LibreOffice*', 'program', 'soffice.exe'),
            '/Applications/LibreOffice.app/Contents/MacOS/soffice',
            '/usr/bin/soffice', '/usr/bin/libreoffice',
            '/usr/lib/libreoffice/program/soffice', '/opt/libreoffice/program/soffice']
    for pat in pats:
        hits = sorted(glob.glob(pat))
        if hits:
            return hits[0]
    return None


def _libs_hint(pkg):
    return "缺 %s：pip install %s（或把已含该库的目录指到 DOC_WORK_LIBS）" % (pkg, pkg)


def _fixtures_dir():
    r"""名册样本目录：DOC_WORK_FIXTURES → 仓库 fixtures/。"""
    for p in _env_paths('DOC_WORK_FIXTURES'):
        if os.path.isdir(p):
            return os.path.normpath(p)
    return os.path.normpath(os.path.join(SKILL_DIR, 'fixtures'))


def _tmp_dir():
    """跑名册/自检的落盘目录（默认仓库内 _tmp，已 gitignore）。"""
    for p in _env_paths('DOC_WORK_TMP'):
        return os.path.normpath(p)
    return os.path.normpath(os.path.join(SKILL_DIR, '_tmp'))


def _first(paths):
    for p in paths:
        if p and os.path.exists(p):
            return p
    return None


def run_capture(cmd, cwd=None, timeout=180, extra_env=None):
    """跑外部命令。中文输出按 utf-8 试、失败退 gbk——Windows 控制台默认 GBK，
    父进程硬解会抛 UnicodeDecodeError 且异常落在 reader 线程里，看着像卡住。
    extra_env：名册步骤要临时改环境（例如给裸解释器格指定 DOC_WORK_PYTHON）时用，不改本进程。"""
    env = dict(os.environ, PYTHONIOENCODING='utf-8')
    if extra_env:
        for k, v in extra_env.items():
            if v is None:
                env.pop(k, None)      # null = 这一步要「没有这个变量」（裸解释器发现序格要用）
            else:
                env[k] = v
    p = subprocess.run(cmd, cwd=cwd, capture_output=True, timeout=timeout, env=env)
    def dec(b):
        for enc in ('utf-8', 'gbk', 'mbcs'):
            try:
                return b.decode(enc)
            except Exception:
                continue
        return b.decode('utf-8', 'ignore')
    return p.returncode, dec(p.stdout or b''), dec(p.stderr or b'')


def _need(path, kind='文件'):
    if not path or not os.path.exists(path):
        sys.stderr.write('找不到%s: %s\n' % (kind, path))
        sys.exit(2)
    return os.path.abspath(path)


def _png_from_pdf(pdf, outdir, pages, dpi=150):
    """PDF → 指定页 PNG。唯一实现在 scripts/pdf2png.py（渲染铁律：图数必须等于页数）。"""
    import pdf2png
    return pdf2png.raster(pdf, outdir, pages, dpi)


_CAPS = {}

# ── Office 套件识别（2026-12-16 WPS 适配）────────────────────────────────
# 旧口径见 references/environment.md：「WPS 顶替 → 按 COM 不可用走降级通道」。
# 实测推翻它：KWPS/KET/KWPP 覆盖了 render / measure / recalc / 溢出四条通道
# 所需的全部调用（ExportAsFixedFormat 6 参与 Word 同签名、导出的 PDF 字节数一致；
# CalculateFullRebuild、TextFrame2.TextRange.BoundHeight 均在）。所以 WPS 提为正式通道，
# 但两侧不等价，差异集中在 ProgID / 进程名 / 静默方式 / 僵尸判据四处——那四条住在
# scripts/office_suite.ps1（脚本侧）与本节（入口侧），判据只在這裡定一次。
MS_PROGIDS = {'word': 'Word.Application', 'excel': 'Excel.Application', 'ppt': 'PowerPoint.Application'}
# WPS 真实 ProgID 是 KWPS / KET / KWPP。旧文档写的 ET.Application、WPP.Application 在
# 12.1 上根本没注册（实测）；保留为次选只为兼容更早版本。
WPS_PROGIDS = {'word': ('KWPS.Application', 'WPS.Application'),
               'excel': ('KET.Application', 'ET.Application'),
               'ppt': ('KWPP.Application', 'WPP.Application')}
# 微软 ProgID 的 CLSID（小写全长）。KWPS 的 CLSID 与 Word 同样以 000209ff 开头，只差后缀，
# 所以判归属必须比整串——前缀判等会把 WPS 顶替看成真 Word。
MS_CLSIDS = {'Word.Application': '{000209ff-0000-0000-c000-000000000046}',
             'Excel.Application': '{00024500-0000-0000-c000-000000000046}',
             'PowerPoint.Application': '{91493441-5a91-11cf-8700-00aa0060263b}'}
ZERO_CLSID = '{00000000-0000-0000-0000-000000000000}'

_OFFICE_PS = r"""
$ErrorActionPreference='Continue'
@('WINWORD','EXCEL','POWERPNT') | ForEach-Object {
  @(Get-Process $_ -EA SilentlyContinue | Where-Object { [string]::IsNullOrWhiteSpace($_.MainWindowTitle) -or
    ($_.MainWindowTitle -notmatch ' - ' -and $_.MainWindowTitle -match '^(?i)(Microsoft )?(Word|Excel|PowerPoint)$') }) |
  Stop-Process -Force -EA SilentlyContinue }
# 注：这里刻意不收拾 wps/et/wpp——WPS 常驻多个无窗口的正常实例，按名杀等于关用户的文档
foreach ($p in 'Word.Application','KWPS.Application','WPS.Application','Excel.Application','KET.Application','ET.Application','PowerPoint.Application','KWPP.Application','WPP.Application') {
  $clsid = $null
  foreach ($r in 'Registry::HKEY_CLASSES_ROOT','Registry::HKEY_CURRENT_USER\Software\Classes','Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Classes','Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Classes') {
    $v = (Get-ItemProperty "$r\$p\CLSID" -EA SilentlyContinue).'(default)'
    if ($v) { $clsid = $v.ToLowerInvariant(); break }
  }
  if (-not $clsid) { Write-Output ("OFFPROBE|$p|noprogid||") ; continue }
  try {
    $o = New-Object -ComObject $p
    $ver = $o.Version
    $nm = ''
    try { $nm = $o.Name } catch {}
    try { $o.Quit() } catch {}
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch {}
    $nm = ($nm -replace '[\r\n|]', ' ')
    Write-Output ("OFFPROBE|$p|$clsid|ok|$ver|$nm")
  } catch {
    $m = ($_.Exception.Message -replace '[\r\n|]', ' ')
    Write-Output ("OFFPROBE|$p|$clsid|fail|$m")
  }
}
"""


def _office_probe():
    r"""一次 PowerShell 起进程探完九个 ProgID 的 CLSID 归属与能否激活（同进程缓存）。

    合并探测比原先 word/excel/ppt 各起一次 pwsh 更省（三个子进程 → 一个），且必须先起
    再判——可用性以激活为准。理由见 office_suite.ps1 头注释：WPS 的 LocalServer32 在本机
    四个注册视图里都查不到，但三件套都能正常激活干活；照社区那种「跟完整条注册链」的判据
    会在这类机器上全员假阳性。链断（CLSID 零值）单独记 broken，那是 WPS 自动更新写坏注册
    的形态（报 80040154），提示修 WPS 而不是提示装 Office。"""
    if 'office' in _CAPS:
        return _CAPS['office']
    d = {}
    if os.name == 'nt':
        try:
            rc, out, err = run_capture(PS_HEAD + ['-Command', _OFFICE_PS], timeout=240)
            for line in (out or '').splitlines():
                if not line.startswith('OFFPROBE|'):
                    continue
                _, pid_, clsid, st, ver, nm = (line.split('|') + ['', '', '', '', '', ''])[:6]
                d[pid_] = {'clsid': clsid, 'state': st, 'ver': ver, 'name': nm}
        except Exception:
            d = {}
    _CAPS['office'] = d
    return d


def _family_of(progid, info):
    r"""这个 ProgID 背后是微软还是 WPS——决定脚本用哪套进程名与收尾策略。

    判据顺序只有一条硬路：CLSID 全长比对。实测把另外两条都排除了——
      * app.Name 在 WPS 上是仿冒的：KWPS 返回 "Microsoft Word"、KET 返回 "Microsoft Excel"、
        KWPP 返回 "Microsoft PowerPoint"（2026-12-16 本机三件套逐一验过），拿它判族必然判错。
        社区有插件用「Name 含 WPS 或 Build 以 12.1. 开头」兜底，在这台机器上两者都不成立。
      * app.Build 不统一：Word=16.0.20625、KWPS=12.1.0.30321，但 Excel=20625、KET=30321——
        表格侧只剩裸构建号，单看它分不清两侧。Version 主号能分（WPS 报 12.0、微软报 16.0），
        可 Office 2007 的 Version 也叫 12.0，只能当参考不能定案。
      * 所以比 CLSID：KWPS={000209ff-0000-4b30-…} 与 Word={000209ff-0000-0000-…} 前缀相同、
        后缀不同，必须整串比，比前缀会漏。

    实在判不出（CLSID 读不到）时一律按 wps 处理——误判方向不对称：把 WPS 当微软，脚本就会
    按 WINWORD 那套「按进程名＋窗口标题收拾僵尸」动手，而 WPS 常驻多个无窗口的正常实例，
    等于替用户关掉正在编辑的文档；反过来把微软当 WPS，最多是留几个僵尸进程。"""
    if progid not in MS_PROGIDS.values():
        return 'wps'          # KWPS / KET / KWPP / WPS.Application 这些名字本身就是 WPS 专有
    c = (info or {}).get('clsid', '')
    if c == ZERO_CLSID:
        return 'broken'       # 注册链被写坏（WPS 自动更新的已知形态），激活必失败
    known = MS_CLSIDS.get(progid)
    if c and known:
        return 'ms' if c == known else 'wps'
    return 'wps'              # 判不出：按保守侧处理，见上


def _com_target(role):
    r"""这个角色该用哪个 COM 入口 → (progid, family, version)；没有则 (None, None, None)。

    缺省微软优先。两个环境变量管这件事：DOC_WORK_SUITE=ms|wps 整族切边（对用户可解释、
    与市场既有插件的 suite 口径对齐），DOC_WORK_OFFICE_APP=<ProgID> 钉到具体 ProgID
    （名册要在同一台机器上分别验两条通道，本机就是这么跑的）。"""
    probe = _office_probe()
    pin = os.environ.get('DOC_WORK_OFFICE_APP', '').strip()
    suite = os.environ.get('DOC_WORK_SUITE', '').strip().lower()
    if pin and pin != 'auto':
        order = [pin]
    elif suite == 'wps':
        order = list(WPS_PROGIDS[role])
    elif suite == 'ms':
        order = [MS_PROGIDS[role]]
    else:
        order = [MS_PROGIDS[role]] + list(WPS_PROGIDS[role])
    for progid in order:
        info = probe.get(progid)
        if not info or info['state'] != 'ok':
            continue
        fam = _family_of(progid, info)
        if fam == 'broken':
            continue
        return progid, fam, info['ver']
    return None, None, None


def _has_com_role(role):
    """某个角色的 COM 通道在这台机器上到底通不通（同进程只探一次）。"""
    key = 'com_' + role
    if key in _CAPS:
        return _CAPS[key] is not None
    progid, fam, ver = _com_target(role)
    _CAPS[key] = progid and (progid, fam, ver) or None
    return bool(_CAPS[key])


# App Paths 取 wps.exe 全路径：WPS 卸载项的 InstallLocation 实测为空，DisplayIcon 只给到上级目录，
# 而 App Paths\wps.exe 的默认值正是可执行文件全路径（实测，装到非系统盘也在）。
_APPPATH_KEY = chr(92).join(['SOFTWARE', 'Microsoft', 'Windows', 'CurrentVersion', 'App Paths'])


def _wps_app_dir():
    """WPS 的 office6 目录（里面有 kwpsconvert.exe），拿不到返回 None。"""
    try:
        import winreg
    except ImportError:
        return None
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for exe in ('wps.exe', 'et.exe', 'wpp.exe'):
            try:
                k = winreg.OpenKey(hive, _APPPATH_KEY + chr(92) + exe)
                val = winreg.QueryValueEx(k, None)[0]
                winreg.CloseKey(k)
            except OSError:
                continue
            if val and os.path.exists(val):
                return os.path.dirname(val)
    return None


def _wpscli():
    r"""WPS 自带命令行转换器的入口（2026-12-16 实测）。

    顺序：DOC_WORK_WPSCLI → App Paths\wps.exe 同目录的 kwpsconvert.exe → 常见安装位 glob。
    两处实测细节：
      1. 必须走 kwpsconvert.exe。同名功能的 wpscli.exe 直调被「parent process is not signed
         by ZhuHai Kingsoft」拒（父进程签名校验），换 kwpsconvert 入口才通。
      2. 装到非系统盘、非默认目录是常态（本机即装在自定义目录，环境变量根全落空），
         所以 App Paths 这条注册最可靠——WPS 自己写它，且不受安装位置影响。"""
    if 'wpscli' in _CAPS:
        return _CAPS['wpscli']
    exe = None
    if os.name == 'nt':
        for p in _env_paths('DOC_WORK_WPSCLI'):
            if os.path.exists(p):
                exe = p
                break
        if not exe:
            d = _wps_app_dir()
            if d:
                cand = os.path.join(d, 'kwpsconvert.exe')
                if os.path.exists(cand):
                    exe = cand
        if not exe:
            import glob
            roots = [os.environ.get('PROGRAMFILES', ''), os.environ.get('PROGRAMFILES(X86)', ''),
                     os.environ.get('LOCALAPPDATA', ''), os.environ.get('APPDATA', '')]
            hits = []
            for r in roots:
                if not r:
                    continue
                hits += glob.glob(os.path.join(r, 'WPS Office', '*', 'office6', 'kwpsconvert.exe'))
                hits += glob.glob(os.path.join(r, 'Kingsoft', 'WPS Office', '*', 'office6', 'kwpsconvert.exe'))
            if not hits:
                try:
                    import string
                    for d in [x + ':\\' for x in string.ascii_uppercase if os.path.isdir(x + ':\\')]:
                        hits += glob.glob(os.path.join(d, 'WPS Office', '*', 'office6', 'kwpsconvert.exe'))
                except Exception:
                    pass
            hits = [h for h in hits if os.path.exists(h)]
            if hits:
                exe = sorted(hits)[-1]      # 版本号目录取最新
    _CAPS['wpscli'] = exe
    return exe

def _has_word_com():
    r"""Word 类 COM 通不通——微软 Word 或 WPS 文字（KWPS）任一即可（2026-12-16 WPS 适配）。

    旧写法只认 Word.Application，纯 WPS 机器一律判「缺能力」，render / measure 全退到
    LibreOffice 估算；受限沙箱禁跨进程 RPC 时两侧会一起失败，那种情况仍该报缺。
    具体用哪个 ProgID 由 _com_target('word') 定，脚本侧用 -App 接。"""
    return _has_com_role('word')


def _has_module(mod):
    libs = _pylibs()
    saved = sys.path[:]
    if libs and libs not in sys.path:
        sys.path.insert(0, libs)
    try:
        import importlib
        importlib.import_module(mod)
        return True
    except Exception:
        return False
    finally:
        sys.path[:] = saved


def _side_cap(role, side):
    r"""某角色的某一族（'ms' / 'wps'）通不通。不受 DOC_WORK_OFFICE_APP 钉选影响——
    名册要能在同一台机器上分别点名两侧能力（本机两个都装，正是这么验的）。"""
    key = 'side_' + role + '_' + side
    if key in _CAPS:
        return _CAPS[key]
    probe = _office_probe()
    cands = MS_PROGIDS[role] if side == 'ms' else WPS_PROGIDS[role]
    ok = False
    for progid in ([cands] if isinstance(cands, str) else cands):
        info = probe.get(progid)
        if info and info['state'] == 'ok' and _family_of(progid, info) == side:
            ok = True
            break
    _CAPS[key] = ok
    return ok



def _cap(name):
    r"""名册 requires.caps 用：某通道/某库在这台机器上到底有没有。
    支持 'a|b' 写法——满足任一即可（例：'kit|pymupdf' 表示有任一把 PDF→PNG 的尺子）。"""
    if '|' in name:
        return any(_cap(x) for x in name.split('|') if x)
    if name in ('word', 'word_com', 'office_com'):
        return _has_word_com()
    if name in ('kwps', 'wps_word'):
        return _side_cap('word', 'wps')
    if name in ('ket', 'wps_excel'):
        return _side_cap('excel', 'wps')
    if name in ('kwpp', 'wps_ppt'):
        return _side_cap('ppt', 'wps')
    if name in ('ms_word', 'ms_excel', 'ms_ppt'):
        return _side_cap({'ms_word': 'word', 'ms_excel': 'excel', 'ms_ppt': 'ppt'}[name], 'ms')
    if name == 'wpscli':
        return bool(_wpscli())
    if name == 'wps':
        # 任一 WPS 侧能力即可（名册里「有 WPS 就该能跑」的格子用它）
        return any(_cap(x) for x in ('kwps', 'ket', 'kwpp', 'wpscli'))

    if name == 'kit':
        return bool(_first(NODE_CANDIDATES) and _first(KIT_CANDIDATES))
    if name in ('soffice', 'libreoffice'):
        return bool(_soffice())
    if name == 'pymupdf':
        return _has_module('pymupdf') or _has_module('fitz')
    if name == 'rapidocr':
        return _has_module('rapidocr_onnxruntime') or _has_module('rapidocr')
    if name in ('excel', 'excel_com'):
        return _has_excel_com()
    if name in ('powerpnt', 'ppt_com'):
        return _has_ppt_com()
    if name == 'python_docx':
        return _has_module('docx')
    if name in ('python_pptx', 'pptx'):        # 导入名是 pptx，包名是 python-pptx：两个写法都认
        return _has_module('pptx')
    if name == 'py_alt':                      # 候选序里存在一个核心库齐的解释器（重解才可能成）——同进程只测一次
        if 'py_alt' in _CAPS:
            return _CAPS['py_alt']
        # 注意别排除当前解释器：名册的父进程往往正是那个齐库解释器，而本格真正要问的是
        # 「裸 venv 子进程按候选序能不能找到它」——同一个候选序，找得到即成立。
        ok = any(c and os.path.exists(c) and _has_core(c) for c in PY_CANDIDATES)
        _CAPS['py_alt'] = ok
        return ok
    if name == 'venv':                        # 名册裸解释器格要能开临时 venv，开不了就 SKIP 而不是判红
        try:
            import venv                                # noqa: F401
            return True
        except Exception:
            return False
    return _has_module(name)


# 能力探测的模块根名：这些包 import 半途而废时会留在 sys.modules 里，重试必须先把它们踢掉
_CAP_ROOTS = {'pymupdf': ('pymupdf', 'fitz'), 'rapidocr': ('rapidocr', 'rapidocr_onnxruntime'),
              'python_docx': ('docx',)}


COM_CAPS = ('word', 'word_com', 'office_com', 'excel', 'excel_com', 'powerpnt', 'ppt_com', 'kwps', 'wps_word', 'ket', 'wps_excel', 'kwpp', 'wps_ppt', 'wps', 'ms_word', 'ms_excel', 'ms_ppt')


def _cap_retry(name):
    r"""能力探测跑一次不算（外部评测 P2-3：名册首跑报「缺能力 pdf2docx / rapidocr」，
    同一解释器稍后实测两者都在，第三跑全绿）。库类失败先重导再判；
    COM 类多给两次机会与更长间隔——刚被收尾杀过 Office 进程的机器上
    New-Object 常连抛 80080005（实测：doctor 的 WINWORD 清理后紧跟的 thesis-e2e 被误判缺能力）。"""
    import time as _t
    parts = [x for x in name.split('|') if x]
    tries, gap = (3, 6.0) if any(p in COM_CAPS for p in parts) else (2, 1.5)
    for k in range(tries):
        if _cap(name):
            return True
        if k < tries - 1:
            roots = tuple(x for p in parts for x in _CAP_ROOTS.get(p, (p,)))
            for m in [kk for kk in list(sys.modules) if kk.split('.')[0] in roots]:
                sys.modules.pop(m, None)
            _CAPS.pop(name.split('|')[0], None)      # 同进程缓存的假 False 也要作废，否则重试白做
            _t.sleep(gap)
    return False


COM_FLAKY = ('80080005', 'CO_E_SERVER_EXEC_FAILURE', 'RPC 服务器不可用', '被呼叫方拒绝接收呼叫')


def _com_flaky(text):
    """Word/COM 起进程偶发失败（实测同一条名册首跑红、二跑绿）：这类退码先重试一次再判定。"""
    return any(k in text for k in COM_FLAKY)


def _mkdir_for_file(p):
    r"""-o 指到不存在的目录时先建父目录：实测直接 open 会 FileNotFoundError 退 2，看着像脚本坏了（对方部署也踩在同一行）。"""
    d = os.path.dirname(os.path.abspath(p))
    if d and not os.path.isdir(d):
        os.makedirs(d, exist_ok=True)
    return p


def cmd_spec(argv):
    import collect_spec
    src = _need(argv[0])
    spec = collect_spec.spec_of(src, strict=('--strict' in argv))
    if '-o' in argv:
        out = _mkdir_for_file(argv[argv.index('-o') + 1])
        with open(out, 'w', encoding='utf-8') as f:
            json.dump(spec, f, ensure_ascii=False, indent=1, sort_keys=True)
        print('wrote ' + out)
    else:
        print(json.dumps(spec, ensure_ascii=False, indent=1, sort_keys=True))
    lay = spec.get('layout') or {}
    sc = lay.get('scanned') or {}
    print('SCANNED paras=%s tables=%s textboxes=%s images=%s | 版心=%s | 表宽溢出=%s 缩进异常=%s | 未识别=%s' % (
        sc.get('paragraphs'), sc.get('tables'), sc.get('textboxes'), sc.get('images'),
        lay.get('text_width'), len(lay.get('tbl_over') or []), lay.get('firstline_over'),
        (spec.get('unrecognized') or {}).get('count')))
    return 0


def _invariants(spec, strict=False):
    import verify_format as vf
    rows, bad = [], 0
    for name, path, want in vf.INVARIANTS:
        got = vf.dig(spec, path)
        n = len(got) if isinstance(got, list) else got
        ok = (n == want)
        bad += 0 if ok else 1
        rows.append(('PASS' if ok else 'FAIL', name, '期望 %s 实得 %s' % (want, n)))
    pfp = vf.dig(spec, 'page_field_parts') or []
    split_ok = bool(vf.dig(spec, 'page_split_ok'))
    if len(pfp) > 1 and not split_ok:
        bad += 1
        rows.append(('FAIL', 'PAGE 域落在多个部件', '实得 %s' % (pfp,)))
    elif len(pfp) > 1:
        rows.append(('NOTE', 'PAGE 域在多个页脚部件', '首页不同/奇偶页不同，属正常'))
    elif len(pfp) == 0:
        rows.append(('NOTE', '没有 PAGE 域', '无页码；需要页码就补页脚域（扫描面=word/ 全部 xml 部件含页眉页脚；instrText 与 fldSimple 两种形态都认）'))
    else:
        rows.append(('PASS', 'PAGE 域只在一个部件', '实得 %s' % (pfp,)))
    cov = vf.dig(spec, 'cover') or {}
    if cov.get('detected'):
        rows.append(('NOTE', '封面字段（自动识别）', '、'.join(cov.get('fields_found') or [])[:70]))
        ok2 = cov.get('line_style') in ('border', 'underline')
        if ok2:
            rows.append(('PASS', '封面填空线已实现', '实得 %s' % cov.get('line_style')))
        else:
            # 表格式表单（鉴定表/登记表）前60段同样出现「标签：」形态，此处判红是误伤
            # （历史翻车（表单类）：未动的原件 check 也 FAIL、render 连带退码1）。
            # 整册类必须有线——由 verify_format.py（整册收口）继续判红兜底。
            rows.append(('WARN', '封面填空线未实现', '实得 %s；表单类忽略，论文类跑 verify_format' % cov.get('line_style')))
        rows.append(('NOTE', '封面线端对齐', 'XML 判不了：渲第 1 页跑 layout_probe.py --checks hlines'))
    else:
        rows.append(('NOTE', '未检测到封面', '前 60 段无「标签：」形态'))
    return rows, bad


def _selftest_pptx(tmp):
    """PPT：用版式填出来的册子必须 0 FAIL；Blank 手画的册子必须被判 WARN。"""
    import pptx_fill
    out = []
    pack = os.path.join(tmp, 'p.json')
    open(pack, 'w', encoding='utf-8').write(json.dumps({
        'title': '自检', 'slides': [{'kind': 'section', 'title': '一'},
                                    {'kind': 'content', 'title': '要点', 'bullets': ['甲', '- 乙']}]},
        ensure_ascii=False))
    good = os.path.join(tmp, 'good.pptx')
    import io as _io, contextlib as _cl
    with _cl.redirect_stdout(_io.StringIO()):
        rc = pptx_fill.main(['pptx_fill', pack, good])
    out.append(('PPT 版式填充成功', rc == 0 and os.path.exists(good)))
    import pptx_check
    with _cl.redirect_stdout(_io.StringIO()):
        rc2 = pptx_check.main(['pptx_check', good, '--no-com'])
    out.append(('PPT 正样本 0 FAIL', rc2 == 0))
    from pptx import Presentation
    from pptx.util import Inches
    blank = Presentation()
    s = blank.slides.add_slide(blank.slide_layouts[6])
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text_frame.text = '手画'
    bp = os.path.join(tmp, 'blank.pptx')
    blank.save(bp)
    import io, contextlib
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        pptx_check.main(['pptx_check', bp, '--no-com'])
    out.append(('PPT 手画样本被判 WARN', '非整册手画' in buf.getvalue() and 'WARN' in buf.getvalue()))
    return out


def _selftest_xlsx(tmp):
    """Excel：openpyxl 写的公式没缓存必须 FAIL；用 Excel COM 重算后必须 PASS。"""
    out = []
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(['a', 'b', 'sum'])
    ws.append([2, 3, '=A2+B2'])
    p = os.path.join(tmp, 'x.xlsx')
    wb.save(p)
    import xlsx_check
    import io, contextlib
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        rc_before = xlsx_check.main(['xlsx_check', p, '--no-com'])
    out.append(('Excel 未重算被判红', rc_before == 1 and '公式都有缓存值' in buf.getvalue()))
    # 用 COM 重算；拿不到就跳过（受限沙箱）
    try:
        rc, o, e = run_capture(PS_HEAD + ['-File', os.path.join(HERE, 'xlsx_recalc.ps1'),
                                '-Path', p, '-Out', p.replace('.xlsx', '_rc.xlsx')], timeout=300)
        if rc == 0:
            buf2 = io.StringIO()
            with contextlib.redirect_stdout(buf2):
                rc_after = xlsx_check.main(['xlsx_check', p.replace('.xlsx', '_rc.xlsx'), '--no-com'])
            out.append(('Excel 重算后转绿', rc_after == 0))
        else:
            out.append(('Excel 重算跳过（COM 不可用）', True))
    except Exception:
        out.append(('Excel 重算跳过（异常）', True))
    return out


def cmd_check(argv):
    import collect_spec
    src = _need(argv[0])
    strict = '--strict' in argv
    got = collect_spec.spec_of(src, strict=strict)
    rows, bad = _invariants(got, strict)
    if '--expect' in argv:
        import audit_docx
        exp = json.load(open(argv[argv.index('--expect') + 1], encoding='utf-8'))

        def dig(d, path):
            cur = d
            for k in path.split('.'):
                if not isinstance(cur, dict) or k not in cur:
                    return None
                cur = cur[k]
            return cur

        for path, label in audit_docx.CHECKS:
            want, have = dig(exp, path), dig(got, path)
            if want is None:
                continue
            ok = (want == have)
            ok = ok or (isinstance(want, list) and isinstance(have, list) and want == have)
            bad += 0 if ok else 1
            rows.append(('PASS' if ok else 'FAIL', '期望值 ' + label, '期望 %s 实得 %s' % (want, have)))
    lay = got.get('layout') or {}
    sc = lay.get('scanned') or {}
    if lay.get('firstline_big'):
        rows.append(('NOTE', '大缩进段落 %d 处' % lay['firstline_big'], '4~20 字符，可能是封面排版手法，确认即可'))
    for c in (lay.get('ind_conflict') or [])[:2]:
        rows.append(('NOTE', '缩进声明不一致 段%d' % c['para'], 'firstLine=%s vs firstLineChars=%s(=%s twips)，Word 以字符值为准' % (
            c['firstLine'], c['firstLineChars'], c['chars_as_twips'])))
    if (got.get('unrecognized') or {}).get('textboxes'):
        rows.append(('NOTE', '文本框 %d 个' % got['unrecognized']['textboxes'], '框内文字不在 paragraphs 里，判内容须单独过一遍'))
    hd = got.get('heading') or {}
    if not (hd.get('l1') or {}).get('count') and hd.get('style_only'):
        # 标题全靠内置样式、body 无 outlineLvl：本技能 l1 取不到值，规格会整段落空却全绿
        # （2026-12-15 外部评测 P1-1 的掩护效应）。判据不静默，出声并给出改法。
        rows.append(('WARN', '标题只带样式名 %d 段' % hd['style_only'],
                     'l1 计数为 0 是因为没写 w:outlineLvl（样式名 %s）；这类稿子按样式名核对标题，或给标题段补 outlineLvl 再跑 spec' %
                     (', '.join((hd.get('style_names') or [])[:3]))))
    oin = got.get('outline_inherited') or []
    if oin:
        # R2（第六轮复测）：样式继承字号的章形标题不落 outline_missing 判红面，也不能静默漏——
        # 单列 WARN 出声；判正文还是判标题由人定，改法给足。
        rows.append(('WARN', '章形标题靠样式继承字号 %d 段' % len(oin),
                     '形态像「第N章/第N节/N.N」且无大纲级别，但没写显式字号，判红口径（显式字号）覆盖不到；' +
                     '确认是标题就补 w:outlineLvl，确认是正文可忽略'))
    if lay.get('heading_with_indent'):
        rows.append(('NOTE', '标题带首行缩进 %d 处' % lay['heading_with_indent'], '多为模板惯例，按既有文件口径判'))
    for c in (lay.get('ind_conflict') or [])[:3]:
        rows.append(('DETAIL', '缩进矛盾 段%d' % c['para'], 'firstLine=%s twips vs firstLineChars=%s(=%s twips) %s' % (
            c['firstLine'], c['firstLineChars'], c['chars_as_twips'], c['text'])))
    print('== %s | paras=%s tables=%s textboxes=%s images=%s | 版心=%s' % (
        os.path.basename(src), sc.get('paragraphs'), sc.get('tables'),
        sc.get('textboxes'), sc.get('images'), lay.get('text_width')))
    for st, name, note in rows:
        print('%-4s %-28s %s' % (st, name, note))
    print('---- FAIL 合计 %d' % bad)
    return 0 if bad == 0 else 1


def cmd_normalize(argv):
    r"""查/修 OOXML 子元素定序。缺省即修（底层 ooxml_normalize 的默认行为就是重排落盘）；
    --check 只查不改，--fix 是显式声明「要改」的别名，两个入口都认（外部评测 P1-2：
    旧转发把无 --fix 一律按 --check 送、又把 --fix 原样透传给不认它的底层，于是「修」经总入口不可达）。"""
    positional = [a for a in argv if not a.startswith('-')]
    if not positional:
        sys.stderr.write('normalize 缺参数。用法: ' + _usage_of('normalize') + '\n')
        return 2
    src = _need(positional[0])
    fwd = ['--check'] if '--check' in argv else []
    if '-o' in argv:
        fwd += ['-o', argv[argv.index('-o') + 1]]
    elif '--output' in argv:
        fwd += ['-o', argv[argv.index('--output') + 1]]
    rc, out, err = run_capture([PY, os.path.join(HERE, 'ooxml_normalize.py'), src] + fwd)
    sys.stdout.write(out)
    sys.stderr.write(err)
    return rc


def _reap_word_pids(pidfile):
    r"""渲图超时后的精确收尾（装机实测 P1-3 次生问题）：只收拾本次启动、且无主窗口的实例。

    2026-12-16 修两处：
      1. 老写法 flt 那行末尾多一个逗号，flt 成了元组，下一行字符串拼接必抛 TypeError，
         而整块被 except Exception: pass 吞掉——「按 PID 精确收尾」从来没真的杀过进程。
      2. 只查 WINWORD；WPS 侧进程名是 wps/et/wpp。现在按 PID 收，进程名不再重要。
    有窗口的一个不碰；回执读不到就什么都不杀。"""
    try:
        pids = [x.strip() for x in open(pidfile, encoding='utf-8').read().split(',') if x.strip().isdigit()]
    except OSError:
        pids = []
    try:
        os.remove(pidfile)
    except OSError:
        pass
    if not pids:
        return
    # 应用壳标题（没打开任何文档）也算僵尸。WPS 的中文窗口名一律以 WPS 开头，不必写死中文名
    ps = ('$ids=@(' + ','.join(pids) + ');' +
          '$ws=@(Get-Process -Id $ids -EA SilentlyContinue | Where-Object {' +
          "[string]::IsNullOrWhiteSpace($_.MainWindowTitle) -or " +
          "($_.MainWindowTitle -notmatch ' - ' -and $_.MainWindowTitle -match '^\\s*(?i)(Microsoft )?(Word|Excel|PowerPoint|WPS)')" +
          '});' +
          'if($ws){$ws|Stop-Process -Force -EA SilentlyContinue;' +
          '[Console]::Error.WriteLine("REAP_BY_PID="+$ws.Count)}' +
          'else{[Console]::Error.WriteLine("REAP_BY_PID=0")}')
    try:
        run_capture(PS_HEAD + ['-Command', ps], timeout=60)
    except Exception:
        pass



def _kit_render_to(out, node, kit, pdf, pages, label):
    r"""Kit render 落盘统一步法（外部评测 P1-2）：kit 自己 mkdir --output-dir，
    把已存在的目录交给它只会 EEXIST——渲进 out/_kit（先确保不存在），
    图搬回 out 再删临时层；e2 一律透出，退 0 但零图也算失败（图数=页数）。
    返回 (退码, 打印行尾注)；调用方负责打 CHANNEL= 行。"""
    kitout = os.path.join(out, '_kit')
    shutil.rmtree(kitout, ignore_errors=True)
    rc, o, e = run_capture([node, kit, 'render', '--input', pdf, '--output-dir', kitout,
                            '--pages', pages], timeout=300)
    sys.stdout.write(o)
    if e:
        sys.stderr.write(e + '\n')
    want = len([x for x in str(pages).split(',') if x.strip()])
    moved = 0
    if rc == 0:
        for fn in sorted(os.listdir(kitout)) if os.path.isdir(kitout) else []:
            if fn.lower().endswith('.png'):
                shutil.move(os.path.join(kitout, fn), os.path.join(out, fn))
                moved += 1
    shutil.rmtree(kitout, ignore_errors=True)
    print('PNG=%d/%d（降级通道同样按「图数=页数」收口）' % (moved, want))
    if rc != 0 or moved < want:
        return 3
    return 0


def cmd_render(argv):
    src = _need(argv[0])
    out = argv[argv.index('--out') + 1] if '--out' in argv else None
    if not out:
        sys.stderr.write('需要 --out 目录\n')
        return 2
    os.makedirs(out, exist_ok=True)
    if '--pages' in argv:                       # pwsh 把不加引号的 1,2,3 拆成三个 argv（12-14 实测只剩 WANT=1）——拼回去
        i = argv.index('--pages') + 1
        parts = [argv[i]] if i < len(argv) else []
        j = i + 1
        while j < len(argv) and argv[j].isdigit():
            parts.append(argv[j])
            j += 1
        pages = ','.join(parts) if parts else '1'
    else:
        pages = '1'
    ps1 = os.path.join(HERE, 'word_pagepng.ps1')
    progid, fam, ver = (None, None, None)
    if os.environ.get('DOCWK_FORCE_KIT') == '1':
        rc, o, e = 4, '', ''      # 自检/受限沙箱可用：跳过 Word 类 COM，直接验降级通道
    else:
        # Word 类 COM：微软 Word 优先，只有 WPS 的机器（或 DOC_WORK_OFFICE_APP 指过去）走 KWPS。
        # 实测两侧 6 参 ExportAsFixedFormat 同签名、同一文件导出的 PDF 字节数一致，所以 WPS
        # 不是「凑合能用」，而是并列通道——但口径不同，CHANNEL 必须分开印，别混着报。
        progid, fam, ver = _com_target('word')
        # 超时收尾归调用方管（装机实测 P1-3）：300s 到点杀的是 powershell，ps1 的 finally 来不及跑，
        # 遗留实例下次会被当幽灵收拾——WPS 侧更危险，它常驻多个无窗口的正常实例，只能按 PID 收。
        pidfile = os.path.join(_scratch_root(), 'docwk_wordpid_%d.txt' % os.getpid())
        try:
            cmd = PS_HEAD + ['-File', ps1, '-Path', src, '-Pages', pages, '-OutDir', out,
                             '-PyExe', PY, '-PidFile', pidfile]
            if progid:
                cmd += ['-App', progid]
            rc, o, e = run_capture(cmd, timeout=300)
        except subprocess.TimeoutExpired as te:
            _reap_word_pids(pidfile)
            sys.stderr.write('WORD_TIMEOUT=300s：Word 类 COM 出图超时，已按本次 PID 回执精确收尾（有窗口＝你在用，绝不代关）。'
                             '再跑可设 DOCWK_FORCE_KIT=1 直接走降级链。\n')
            # 第 10 份外部评测 F5：曾让用户「见上面 T_* 行」却从不转发子进程输出——
            # subprocess.run 超时已 kill 并回收残余管道，这里把抓到的分步计时原样透出。
            _to = getattr(te, 'stderr', b'') or b''
            _tt = getattr(te, 'output', None) or getattr(te, 'stdout', b'') or b''
            if _to or _tt:
                sys.stderr.write('WORD_TIMEOUT 子进程输出如下（SUITE/T_OPEN/T_REPAG/T_EXPORT 缺哪行，就断在哪一步）：\n')
                if _tt:
                    sys.stderr.write(_tt.decode('utf-8', 'ignore'))
                if _to:
                    sys.stderr.write(_to.decode('utf-8', 'ignore'))
            rc, o, e = 4, '', ''
        sys.stdout.write(o)
        if e:
            sys.stderr.write(e)   # 诊断（GHOST_CLEAN / SUITE / T_* 等）走 stderr，也得让用户看见（外部评测 P1-3）
        if rc == 0:
            print('CHANNEL=' + ('wps（WPS 文字导出，版式按 WPS 口径；与 Word 可能有分页差，须写进交付说明）'
                                 if fam == 'wps' else 'word'))
            return 0
    if rc == 3:
        # Word 打开了（word_pagepng 已打 WORD_PAGES=），图数不足≠COM不可用——不许谎报降级
        # （核查过：--pages 1,2 超页时曾谎报 CHANNEL=kit，白跑一趟还红）
        print('CHANNEL=' + ('wps（WPS 文字可用但图数不足：对照上面 WORD_PAGES 收敛 --pages，或查光栅化一步（Kit / PyMuPDF））'
              if fam == 'wps' else 'word（Word 可用但图数不足：对照上面 WORD_PAGES 收敛 --pages，或查光栅化一步（Kit / PyMuPDF））'))
        return 3
    if rc == 2:
        return 2
    # COM 不可用（两侧都没装，或沙箱禁跨进程 RPC）→ 降级通道：Kit 优先，其次系统 LibreOffice + 光栅化
    node, kit, soff = _first(NODE_CANDIDATES), _first(KIT_CANDIDATES), _soffice()
    if not (node and kit) and not soff:
        print('CHANNEL=none（Word/KWPS 都不可用，且没找到 Kit / LibreOffice——装任一个，见 README 依赖矩阵）')
        return 4
    tmp = tempfile.mkdtemp(prefix='docwk_')
    pdf = os.path.join(tmp, 'conv.pdf')
    try:
        if node and kit:
            rc1, o1, e1 = run_capture([node, kit, 'convert', '--input', src, '--output', pdf], timeout=300)
            if rc1 == 0 and os.path.exists(pdf):
                rc2 = _kit_render_to(out, node, kit, pdf, pages, 'docx')
                print('CHANNEL=kit（Word/KWPS 不可用，已降级；线宽/灰线与 Word 可能有差，须写进交付说明）' if rc2 == 0
                      else 'CHANNEL=kit 未产出足额页图（退 3；原因见上面 render 错误行与 PNG=n/n，别按「降级成功」写交付说明）')
                return rc2
            sys.stderr.write(o1 + e1 + '\n')
            print('KIT convert 失败，改试 LibreOffice')
        if not soff:
            print('CHANNEL=none（Kit 与 LibreOffice 都不可用）')
            return 4
        rc1, o1, e1 = run_capture([soff, '--headless', '--convert-to', 'pdf', '--outdir', tmp, src], timeout=300)
        gen = os.path.join(tmp, os.path.splitext(os.path.basename(src))[0] + '.pdf')
        if not os.path.exists(gen):
            gen = pdf if os.path.exists(pdf) else None
        if rc1 != 0 or not gen:
            sys.stderr.write(o1 + e1 + '\n')
            print('CHANNEL=none（LibreOffice 转 PDF 失败）')
            return 4
        rc2 = _png_from_pdf(gen, out, pages)
        print('CHANNEL=lo（LibreOffice 渲染；版式/分页与 Word 有差，须写进交付说明）')
        return rc2
    finally:
        shutil.rmtree(tmp, ignore_errors=True)





def cmd_pdf_render(argv):
    r"""PDF → 指定页 PNG（PyMuPDF 光栅化）。
    用途：只有 PDF 原件要对照版面时（docx 请走 render，让它先经 Word/Kit 出图）。
    图数不足即退 3——不许「渲染成功但没图」。"""
    if not argv or '--out' not in argv:
        sys.stderr.write('用法: docwk.py pdf-render IN.pdf --out 目录 [--pages 1,2] [--dpi 150]\n')
        return 2
    src = _need(argv[0])
    out = argv[argv.index('--out') + 1]
    os.makedirs(out, exist_ok=True)
    i = argv.index('--pages') + 1 if '--pages' in argv else None
    pages = 'all'
    if i is not None and i < len(argv):
        parts = [argv[i]]
        j = i + 1
        while j < len(argv) and argv[j].isdigit():   # pwsh 会把不加引号的 1,2 拆成三个 argv
            parts.append(argv[j])
            j += 1
        pages = ','.join(parts)
    dpi = int(argv[argv.index('--dpi') + 1]) if '--dpi' in argv else 150
    rc = _png_from_pdf(src, out, pages, dpi)
    if rc in (0, 3):
        print('CHANNEL=pymupdf（PDF 已是最终版面；对照原件逐页看，别拿它当 docx 的版式判据）')
    return rc


def cmd_pass(script, argv, extra_first=None):
    src = _need(argv[0])
    rest = argv[1:]
    cmd = [PY, os.path.join(HERE, script)] + ([src] if extra_first is None else [src]) + rest
    rc, out, err = run_capture(cmd)
    sys.stdout.write(out)
    sys.stderr.write(err)
    return rc


def _fill(argv):
    """fill 的三个位置参数都是路径，先查在不在——报 ENOENT traceback 比报"文件不在"更让人抓瞎。"""
    if len(argv) < 3:
        sys.stderr.write('用法: docwk.py fill IN.docx PACKS.json OUT.docx [--packs] [--dry-run]\n')
        return 2
    for i, label in ((0, 'IN.docx'), (1, 'PACKS.json')):
        if not os.path.exists(argv[i]):
            sys.stderr.write('找不到 %s: %s\n' % (label, argv[i]))
            return 2
    return cmd_pass('fill_docx.py', argv)


def _pylibs():
    r"""PDF 扩展库目录（pypdf / pdf2docx / PyMuPDF / rapidocr / pdfplumber）。
    顺序：DOC_WORK_LIBS → 仓库 libs/ → 宿主工作区的常驻目录。
    返回 None 表示直接用解释器自身的 site-packages（pip 装过即可用）。"""
    for p in _env_paths('DOC_WORK_LIBS'):
        if os.path.isdir(p):
            return p
    if os.path.isdir(os.path.join(SKILL_DIR, 'libs')):
        return os.path.join(SKILL_DIR, 'libs')
    # 宿主工作区把常驻库放在 <工作区>/工具/doc-pylibs 时，向上逐级找到它（最多 6 级）
    d = HERE
    for _ in range(6):
        d = os.path.dirname(d)
        cand = os.path.join(d, '工具', 'doc-pylibs')
        if os.path.isdir(cand):
            return cand
    return None


def cmd_pdf2docx(argv):
    """模板类 PDF 的第一步：转成可编辑 docx（之后渲图对照 + 逐段替换）。"""
    if len(argv) < 2:
        sys.stderr.write('用法: docwk.py pdf2docx IN.pdf OUT.docx\n')
        return 2
    src, out = _need(argv[0]), argv[1]
    libs = _pylibs()
    if libs:
        sys.path.insert(0, libs)
    try:
        from pdf2docx import Converter
    except ImportError:
        sys.stderr.write(_libs_hint('pdf2docx') + '（当前库目录: %s）\n' % (libs or '解释器 site-packages'))
        return 3
    import time
    t0 = time.time()
    cv = Converter(src)
    try:
        cv.convert(out)
    finally:
        cv.close()
    if not os.path.exists(out):
        sys.stderr.write('pdf2docx 没产出文件\n')
        return 1
    print('PDF2DOCX ok sec=%.1f out=%s size=%dKB' % (time.time() - t0, out, os.path.getsize(out) // 1024))
    print('下一步：docwk.py render 从新版渲图 → 与原件页图逐项对照 → 再逐段替换（别拿 extract_text 重写）')
    return 0


def _has_excel_com():
    """Excel 类 COM 通不通——微软 Excel 或 WPS 表格（KET）任一即可。名册 excel 格用。"""
    return _has_com_role('excel')


def _has_ppt_com():
    r"""PowerPoint 类 COM 通不通——微软 PowerPoint 或 WPS 演示（KWPP）任一即可。

    注意 WPS 侧的 KWPP 不能写 Visible（实测抛 HRESULT），静默只能靠 WindowState=2；
    这件事由 office_suite.ps1 处理，本函数只管「通不通」。"""
    return _has_com_role('ppt')


def _identity():
    r'''这入口属于哪一侧——只看脚本自身路径与目录内容，不看 cwd。

    四种形态：stamp(插件材料化到用户技能根的副本) / node_modules(直跑安装副本) /
    git(仓库工作副本，发布或开发用) / plain(普通目录副本)。判据是戳文件在不在，
    不是目录名——多份同名副本时，这是盘上唯一带下发来源的标记。'''
    stamp = os.path.join(SKILL_DIR, '.dsh-plugin-stamp.json')
    if os.path.exists(stamp):
        return 'stamp(插件材料化副本)', stamp
    low = HERE.replace(os.sep, '/')
    if '/node_modules/' in low:
        return 'node_modules(安装副本直跑)', ''
    for d in (SKILL_DIR, os.path.normpath(os.path.join(SKILL_DIR, '..'))):
        if os.path.isdir(os.path.join(d, '.git')):
            return 'git(仓库工作副本)', ''
    return 'plain(普通副本)', ''


def _stamp_note(stamp):
    '''插件材料化戳的可读摘要；无戳即本机自建副本。'''
    if not stamp or not os.path.exists(stamp):
        return 'none（非插件下发，本机自建副本）'
    try:
        st = json.load(open(stamp, encoding='utf-8'))
    except Exception as e:
        return '有但读不出：%s' % str(e)[:60]
    return 'plugin=%s v=%s srcHash=%s 材料化=%s' % (st.get('plugin', '?'),
                                                   st.get('pluginVersion', '?'),
                                                   str(st.get('srcHash', ''))[:8],
                                                   str(st.get('materializedAt', ''))[:19])

WPSCLI_MAP = {
    # (输入类, 目标) → kwpsconvert 子命令。输入类按扩展名归，覆盖 WPS 自有格式：
    # word2pdf 官方文档明写吃 .docx/.doc/.dot/.rtf/.wps/.wpt（2026-12-16 查 word2pdf --help）
    ('word', 'pdf'): 'word2pdf',
    ('excel', 'pdf'): 'excel2pdf',
    ('ppt', 'pdf'): 'ppt2pdf',
    ('word', 'photo'): 'word2photo',
    ('excel', 'photo'): 'excel2photo',
    ('ppt', 'photo'): 'ppt2photo',
    ('pdf', 'word'): 'pdf2word',
    ('pdf', 'excel'): 'pdf2excel',
    ('pdf', 'ppt'): 'pdf2ppt',
    ('pdf', 'txt'): 'pdf2txt',
    ('pdf', 'md'): 'pdf2md',
    ('pdf', 'ofd'): 'pdf2ofd',
    ('ofd', 'pdf'): 'ofd2pdf',
    ('caj', 'pdf'): 'caj2pdf',
}
WPS_EXT_CLASS = {'.doc': 'word', '.docx': 'word', '.dot': 'word', '.rtf': 'word', '.wps': 'word', '.wpt': 'word',
                 '.xls': 'excel', '.xlsx': 'excel', '.et': 'excel',
                 '.ppt': 'ppt', '.pptx': 'ppt', '.dps': 'ppt', '.dpt': 'ppt',
                 '.pdf': 'pdf', '.ofd': 'ofd', '.caj': 'caj'}
# COM 另存的格式码（实测 KWPS SaveAs2(…,16) 出 docx、KET SaveAs(…,51) 出 xlsx、
# KWPP SaveAs 不传码即按扩展名出 pptx）
# 金山原生目标（wps/et/dps）格式码 -1：按扩展名推断（名册 wps-native-roundtrip 实测形态），
# 且只有 WPS 侧 COM 认这套——命中微软侧时宁可报「做不到」，别拿 Word 存出个伪 .wps。
WPS_COM_SAVEAS = {'docx': 16, 'xlsx': 51, 'pptx': None, 'wps': None, 'et': None, 'dps': None}
WPS_NATIVE_TO = ('wps', 'et', 'dps')


def cmd_wps_convert(argv):
    r"""WPS 侧转换：CLI（kwpsconvert）优先，没有再退 COM 另存。2026-12-16 WPS 适配新增。

    两条引擎各有边界，都实测过：
      * CLI 能吃的输入最广（含 WPS 自有 .wps/.et/.dps 与 OFD/CAJ），且不需要跨进程 COM——
        受限沙箱里 COM 起不来时它是唯一还能走通的一条。但直调 wpscli.exe 会被
        「parent process is not signed by ZhuHai Kingsoft」拒，必须走 kwpsconvert.exe 入口。
      * COM 负责「转成可继续编辑的 office 文档」（.wps→.docx 等），CLI 没有这些子命令。
        实测 KWPS 按扩展名推断存 .wps、给码 16 存 docx，往返后页数/字数与原件一致。
    """
    src = _need(argv[0])
    to = (argv[argv.index('--to') + 1] if '--to' in argv else '').lower()
    out = argv[argv.index('-o') + 1] if '-o' in argv else None
    rng = argv[argv.index('--range') + 1] if '--range' in argv else None
    ext = os.path.splitext(src)[1].lower()
    kind = WPS_EXT_CLASS.get(ext)
    if not kind:
        sys.stderr.write('不认识的输入类型 %s（支持 doc/docx/dot/rtf/wps/wpt、xls/xlsx/et、ppt/pptx/dps、pdf/ofd/caj）\n' % ext)
        return 2
    if not to:
        to = 'pdf' if kind != 'pdf' else 'word'
    outdir = os.path.join(_tmp_dir(), 'wps-convert')
    if out:
        _mkdir_for_file(os.path.join(out, '_x')) if os.path.isdir(out) or out.endswith(os.sep) else _mkdir_for_file(out)
    else:
        out = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + '.' + to)
    sub = WPSCLI_MAP.get((kind, to))
    cli = _wpscli()
    if cli and sub:
        cmd = [cli, sub, src, '-o', out, '--json'] + (['--range', rng] if rng else [])
        rc, o, e = run_capture(cmd, timeout=300)
        blob = (o or '') + (e or '')
        if '"status":"success"' in blob.replace(' ', '') and os.path.exists(out):
            print('CHANNEL=wps-cli  %s -> %s  out=%s size=%dKB' % (sub, to, out, os.path.getsize(out) // 1024))
            return 0
        sys.stderr.write('WPS CLI 转换未成（退码 %s）：%s\n改试 COM 另存。\n' % (rc, blob.strip()[:200]))
        if kind == 'pdf' or to in ('photo', 'ofd', 'txt', 'md'):
            return 4      # 这几条 COM 侧没有等价能力，别装成功
    if to not in WPS_COM_SAVEAS:
        # 外部评测 P2-1：旧文案把「目标格式不支持」说成「kwpsconvert 没装」，而 CLI 可能上一条命令刚用过。
        print('WPS_CONVERT_NONE（目标格式 %s 不在两条引擎的映射表里；可选：pdf|docx|xlsx|pptx|photo|wps|et|dps。kwpsconvert 本机在场=%s，与本次失败无关）' % (to, '是' if cli else '否'))
        return 4
    role = {'docx': 'word', 'xlsx': 'excel', 'pptx': 'ppt', 'wps': 'word', 'et': 'excel', 'dps': 'ppt'}[to]
    progid, fam, ver = _com_target(role)
    if not progid:
        print('WPS_CONVERT_NONE（COM 也不可用：既没装办公软件，或沙箱禁跨进程 RPC）')
        return 4
    if to in WPS_NATIVE_TO and fam != 'wps':
        print('WPS_CONVERT_NONE（金山原生格式 .%s 需在用的 WPS 侧（%s），本机命中的是微软一侧；DOC_WORK_SUITE=wps 或装 WPS 再试）' % (to, progid))
        return 4
    if fam != 'wps':
        print('WPS_CONVERT_WARN 本机命中的是微软一侧（%s），转换能做，但这不是 WPS 通道' % progid)
    script = 'wps_convert_com.ps1'
    rc, o, e = run_capture(PS_HEAD + ['-File', os.path.join(HERE, script), '-Path', src, '-Out', out,
                                      '-App', progid, '-Format', str(WPS_COM_SAVEAS[to] if WPS_COM_SAVEAS[to] is not None else -1)],
                            timeout=300)
    sys.stdout.write(o)
    sys.stderr.write(e or '')
    if rc == 0 and os.path.exists(out):
        # 外部评测 P1-3：命中微软一侧时行尾仍写死 wps-com——上面刚 WARN 过不是 WPS 通道，
        # 这一行又最容易被抄进交付说明，串标会把 Word 口径的版式真值挂到 WPS 名下。
        print('CHANNEL=%s  %s -> %s  out=%s size=%dKB' % ('wps-com' if fam == 'wps' else 'ms-com', ext, to, out, os.path.getsize(out) // 1024))
        return 0
    print('WPS_CONVERT_FAIL rc=%s（见上面 WPS_ERR 行）' % rc)
    return 4



def cmd_doctor(argv):
    """一次性把「这个会话能用哪条通道」测出来——文档说不清，因为沙箱模式每次都可能不同。"""
    import json
    res = {}
    node, kit, soff = _first(NODE_CANDIDATES), _first(KIT_CANDIDATES), _soffice()
    libs = _pylibs()
    res['kit_cli'] = kit
    res['doc_pylibs'] = libs
    res['soffice'] = soff
    # Office 套件探测（2026-12-16 WPS 适配）：一次 PowerShell 起进程把微软与 WPS 两侧一起探完。
    # 旧写法只探 Word.Application，纯 WPS 机器一律 blocked，四条 COM 通道白丢。
    # 起进程前只收拾微软族的无窗口僵尸——WPS 常驻多个无窗口的正常实例（托盘、云同步），
    # 按名收拾等于替用户关掉他正在编辑的文档，与 office_suite.ps1 同一条规矩。
    suite = {}
    for _role in ('word', 'excel', 'ppt'):
        suite[_role] = _com_target(_role)
    res['office_suite'] = suite
    res['wpscli'] = _wpscli()
    _p, _f, _v = suite['word']
    res['word_com'] = ('ok %s %s' % (_f, _v)) if _p else 'blocked'
    res['word_detail'] = ('progid=' + _p) if _p else '两侧都不可用（未注册或激活失败；受限沙箱会禁跨进程 RPC）'

    # 外部评测 P3：PDFLIBS 行以前只列在场库——缺库不点名、不给连带后果，与 SKILL 的承诺不符。
    # 名册与 requirements-pdf.txt 的口径对齐成七件，缺哪件说哪件的后果。
    _pdf_roster = {'pymupdf': '缺＝render/quick 的 Kit 腿与 pdf/ocr/pdf2docx 全断',
                   'pdf2docx': '缺＝quick 的 PDF→Word 不可用',
                   'pypdf': '缺＝pdf 主引擎（核心档，setup --core 补）',
                   'rapidocr': '缺＝ocr/quick 的扫描件线退 3',
                   'pdfplumber': '缺＝深解析（表格/坐标）没有第二把尺',
                   'reportlab': '缺＝程序化生成 PDF 的兜底没有',
                   'docxtpl': '缺＝Jinja 模板 docx 的旁路没有（主路 fill_docx 不受影响）'}
    res['pdf_libs'] = [m for m in _pdf_roster if _cap(m)]
    # PYLIBS 以前只报库目录、不验库在不在，裸解释器被静默放行到 selftest 才炸（外部评测 P1-4 附带）
    res['py_core'] = {m: bool(_cap(m)) for m in CORE_MODULES + ('pymupdf',)}
    kind, stamp_path = _identity()
    print('TREE     = %s | SKILL_DIR=%s | 脚本=%s' % (kind, SKILL_DIR, HERE))
    print('STAMP    = ' + _stamp_note(stamp_path))
    mfp = os.path.join(HERE, 'regress_manifest.json')
    try:
        print('MANIFEST = %s | 格=%d' % (mfp, len(json.load(open(mfp, encoding='utf-8')).get('cells', []))))
    except Exception as e:
        print('MANIFEST = 读不到（%s）' % str(e)[:60])
    # 装机实测 P2-2：壳与策略、Excel 三件事以前无处可查——P1-1/P1-2 的根因本可在开局 30 秒被点名。
    try:
        rc, o2, e2 = run_capture(PS_HEAD + ['-Command', 'Get-ExecutionPolicy'], timeout=60)
        pol = (o2 or '').strip().splitlines()[-1].strip() if (o2 or '').strip() else 'unknown'
    except Exception:
        pol = 'unknown'
    print('SHELL    = %s | 无旁路策略=%s（本技能起子脚本一律自带 -ExecutionPolicy Bypass，Restricted 也放行）' % (PS_SHELL, pol))
    _p, _f, _v = suite['word'] 
    print('WORD_COM = ' + res['word_com'] + ('（render / word-measure 的版式与页码靠它；走的是 %s 一侧）' % ('微软 Word' if _f == 'ms' else 'WPS 文字')))
    _px, _fx, _vx = suite['excel']
    res['excel_com'] = ('ok %s %s' % (_fx, _vx)) if _px else 'blocked'
    print('EXCEL_COM= ' + res['excel_com'] + ('（xlsx-recalc／缓存过期两条判据靠它）' if _px
                                             else '（两侧都没装或沙箱受限：重算与缓存时效不验，selftest 对应项会跳过）'))
    _pp, _fp, _vp = suite['ppt']
    res['ppt_com'] = ('ok %s %s' % (_fp, _vp)) if _pp else 'blocked'
    print('PPT_COM  = ' + res['ppt_com'] + ('（pptx-check 的溢出/越界两条靠它）' if _pp
                                           else '（两侧都没装或沙箱受限：pptx-check 只出结构断言）'))
    _pr = _office_probe()
    _ms = sorted(k for k, v in _pr.items() if v['state'] == 'ok' and _family_of(k, v) == 'ms')
    _wps = sorted(k for k, v in _pr.items() if v['state'] == 'ok' and _family_of(k, v) == 'wps')
    _bad = sorted(k for k, v in _pr.items() if v['clsid'] == ZERO_CLSID)
    print('OFFICE   = 微软侧 %s | WPS 侧 %s' % (', '.join(_ms) or '无', ', '.join(_wps) or '无'))
    if _bad:
        print('           CLSID 为零值：%s —— COM 注册链被写坏（WPS 自动更新的已知形态，激活报 80040154），修办公软件安装而不是装另一套' % ', '.join(_bad))
    if not _ms and not _wps:
        print('           两侧都起不来：没装，或沙箱禁跨进程 RPC（80080005）——见 references/environment.md')
    print('WPSCLI   = ' + (res['wpscli'] or 'missing（装了 WPS 即有免 COM 的转换通道；判据是注册表 App Paths\\wps.exe 同目录的 kwpsconvert.exe）'))

    print('KIT      = ' + ('ok ' + os.path.basename(kit) if (node and kit) else 'missing（DSH 自带；非 DSH 环境可忽略）'))
    print('SOFFICE  = ' + (soff or 'missing（装 LibreOffice 即有通用渲染/导出通道）'))
    _lack = [m for m, v in res['py_core'].items() if not v]
    print('PYLIBS   = ' + (libs or '解释器 site-packages（%s）' % (sys.executable or '?')) + ' | 逐库: ' +
          ' '.join('%s=%s' % (m, 'ok' if v else 'MISS') for m, v in res['py_core'].items()))
    if _lack:
        _cons = '（连带：pymupdf 缺＝Word 不可用时 render 出不了图、pdf/ocr 链退 3）' if 'pymupdf' in _lack else ''
        print('         本解释器缺 %s：跑 docwk.py setup --core 补齐（捆绑解释器初装也缺 pymupdf，补一次即齐）；'               '或走启动器 powershell -NoProfile -ExecutionPolicy Bypass -File scripts/docwk.ps1 <子命令>'               '（捆绑解释器优先，补齐后核心库齐）%s' % (','.join(_lack), _cons))
    _lack_pdf = [m for m in _pdf_roster if m not in res['pdf_libs']]
    print('PDFLIBS  = ' + (', '.join(res['pdf_libs']) or 'none') + ' | 逐库后果: ' +
          (', '.join('%s → %s' % (m, _pdf_roster[m]) for m in _lack_pdf) if _lack_pdf else '七件全在场') +
          ('（一键补: docwk.py setup）' if _lack_pdf else ''))
    if suite['word'][0]:
        best = 'Word（版式/页码以它为准）' if suite['word'][1] == 'ms' else 'WPS 文字（版式按 WPS 口径；交付说明要写明与 Word 可能有分页差）'
    else:
        best = 'Kit' if (node and kit) else ('LibreOffice' if soff else 'none')
    print('建议通道 = ' + best + ('' if best == 'none' else '（判版式用 render；页码实测用 word-measure，只有带书签的 PDF 原件才用 toc-from-pdf）'))
    if best == 'none':
        print('提示：装 LibreOffice、Microsoft Office 或 WPS 任一个即可跑渲染类子命令；只读/改写内容不需要它们。')
    return 0


def _toc_from_pdf(argv):
    src = _need(argv[0])
    if not src.lower().endswith('.pdf'):
        sys.stderr.write('toc-from-pdf 要的是 PDF（拿 docx 就先 docwk.py render 或 Kit convert 出 PDF）\n')
        return 2
    return cmd_pass('toc_from_pdf.py', argv)


def cmd_selftest(argv):
    """用生成的样本验证断言真的会咬人：正样本必须全绿，负样本必须在指定项上变红。"""
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    import collect_spec

    tmp = tempfile.mkdtemp(prefix='docwk_selftest_')
    good = os.path.join(tmp, 'good.docx')
    bad = os.path.join(tmp, 'bad.docx')
    try:
        d = Document()
        d.add_paragraph('正文第一段，用来说明断言基线。')
        p = d.add_table(rows=1, cols=2)
        d.add_paragraph('如图1-1所示，这是测试图注的引用句。')
        d.add_paragraph('图1-1 测试图注')
        d.save(good)

        d2 = Document()
        p0 = d2.add_paragraph('正文第一段，用来说明断言基线。')
        pPr = p0._p.get_or_add_pPr()
        ind = OxmlElement('w:ind')
        ind.set(qn('w:firstLineChars'), '20000')
        pPr.append(ind)
        t = d2.add_table(rows=1, cols=2)
        tblPr = t._tbl.tblPr
        e = OxmlElement('w:tblInd')
        e.set(qn('w:w'), '1644')
        tblPr.append(e)
        for g in t._tbl.iter(qn('w:gridCol')):
            g.set(qn('w:w'), '5000')
        d2.add_paragraph('如图1-1所示，这是测试图注的引用句。')
        d2.add_paragraph('图1-1 测试图注')
        pc = d2.add_paragraph('缩进矛盾段：firstLine=560 与 firstLineChars=200 同时声明。')
        pPr2 = pc._p.get_or_add_pPr()
        ind2 = OxmlElement('w:ind')
        ind2.set(qn('w:firstLine'), '560')
        ind2.set(qn('w:firstLineChars'), '200')
        pPr2.append(ind2)
        d2.save(bad)

        g = collect_spec.spec_of(good)
        b = collect_spec.spec_of(bad)
        checks = [
            ('正样本 表宽溢出=0', len((g['layout'].get('tbl_over') or [])) == 0),
            ('正样本 缩进异常=0', g['layout'].get('firstline_over') == 0),
            ('负样本 表宽溢出>0', len((b['layout'].get('tbl_over') or [])) > 0),
            ('负样本 缩进异常>0', b['layout'].get('firstline_over') > 0),
            ('负样本 断言数>0', _invariants(b)[1] > 0),
            ('负样本 缩进矛盾>0', len(b['layout'].get('ind_conflict') or []) > 0),
            ('正样本 未识别=0', (g.get('unrecognized') or {}).get('count') == 0),
        ]
        # --- PPT / Excel 回归：造样本 → 断言必须按预期变红/变绿 ---
        try:
            checks += _selftest_pptx(tmp)
        except Exception as e:
            checks.append(('PPT 回归跑不起来: %s' % str(e)[:60], False))
        try:
            checks += _selftest_xlsx(tmp)
        except Exception as e:
            checks.append(('Excel 回归跑不起来: %s' % str(e)[:60], False))

        # --- sweep 清场判据（第 11 份外部评测建议 2＋P3）：合成假树验「只认戳认主」 ---
        import contextlib, io as _io
        def _mk(p, stamp=None):
            os.makedirs(p, exist_ok=True)
            open(os.path.join(p, 'marker.txt'), 'w').write('x')
            if stamp is not None:
                json.dump({'plugin': stamp},
                          open(os.path.join(p, '.dsh-plugin-stamp.json'), 'w', encoding='utf-8'))
        hA = os.path.join(tmp, 'hA'); hB = os.path.join(tmp, 'hB'); hC = os.path.join(tmp, 'hC')
        cA = os.path.join(tmp, 'cacheA')
        _mk(os.path.join(hA, 'skills', 'doc-work'), SWEEP_PLUGIN)
        _mk(os.path.join(hA, SWEEP_PLUGIN))          # 心跳目录按包名专属，无戳概念
        _mk(cA)
        _mk(os.path.join(hB, 'skills', 'doc-work'), 'other-plugin')
        _mk(os.path.join(hC, 'skills', 'doc-work'))
        with contextlib.redirect_stdout(_io.StringIO()):
            rc_dry = cmd_sweep(['--home', hA, '--cache', cA])
            # dry 态必须在 --yes 之前抓取：断言列表现场求值，届时 hA 三处早删掉了
            _dry_kept = all(os.path.isdir(x) for x in (os.path.join(hA, 'skills', 'doc-work'),
                                                       os.path.join(hA, SWEEP_PLUGIN), cA))
            ownedB, keptB, _ab = _sweep_plan(hB, os.path.join(tmp, 'no-cache'))
            rc_b = cmd_sweep(['--home', hB, '--cache', os.path.join(tmp, 'no-cache-B')])
            rc_c = cmd_sweep(['--home', hC, '--cache', os.path.join(tmp, 'no-cache-C')])
            rc_yes = cmd_sweep(['--home', hA, '--cache', cA, '--yes'])
        checks += [
            ('sweep dry 三处全认主且不落删',
             rc_dry == 0 and ownedB == [] and len(keptB) == 1 and _dry_kept),
            ('sweep 戳不认主保留', rc_b == 0 and os.path.isdir(os.path.join(hB, 'skills', 'doc-work'))),
            ('sweep 无戳保留', rc_c == 0 and os.path.isdir(os.path.join(hC, 'skills', 'doc-work'))),
            ('sweep --yes 只删认主三处',
             rc_yes == 0 and not os.path.exists(os.path.join(hA, 'skills', 'doc-work'))
             and not os.path.exists(os.path.join(hA, SWEEP_PLUGIN)) and not os.path.exists(cA)
             and os.path.isdir(os.path.join(hB, 'skills', 'doc-work'))),
        ]

        bad_n = 0
        for name, ok in checks:
            bad_n += 0 if ok else 1
            print('%-4s %s' % ('PASS' if ok else 'FAIL', name))
        print('---- SELFTEST FAIL %d' % bad_n)
        return 0 if bad_n == 0 else 1
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _inject_app(argv, role):
    r"""没显式给 --app、也没 --no-com 时，按探测结果把 ProgID 递给底层脚本。

    判族只放这一处而不是让各 ps1 自己猜：两侧对「这是不是 WPS」各判各的，
    收尾策略就会分叉（WPS 只能按 PID 收，微软可按窗口收拾）。2026-12-16 WPS 适配。"""
    if '--app' in argv or '--no-com' in argv:
        return argv
    progid, _fam, _ver = _com_target(role)
    return argv + (['--app', progid] if progid else [])



def cmd_xlsx_spec(argv):
    src = _need(argv[0])
    if not src.lower().endswith(('.xlsx', '.xlsm')):
        sys.stderr.write('xlsx-spec 要的是 .xlsx/.xlsm（.xls 先另存为 .xlsx）\n')
        return 2
    return cmd_pass('xlsx_probe.py', argv)


def cmd_xlsx_check(argv):
    src = _need(argv[0])
    if not src.lower().endswith(('.xlsx', '.xlsm')):
        sys.stderr.write('xlsx-check 要的是 .xlsx/.xlsm\n')
        return 2
    return cmd_pass('xlsx_check.py', _inject_app(argv, 'excel'))


def cmd_xlsx_recalc(argv):
    if len(argv) < 2:
        sys.stderr.write('用法: docwk.py xlsx-recalc IN.xlsx OUT.xlsx\n')
        return 2
    src = _need(argv[0])
    dst = os.path.abspath(argv[1])  # 缺陷A（2026-12-15 外部验收）：相对路径会被 Excel COM 按它自己的工作目录解析——入口先归一，ps1 内还有双保险
    _px, _fx, _vx = _com_target('excel')   # 微软 Excel 优先；只有 WPS 的机器命中 KET.Application
    cmd = PS_HEAD + ['-File', os.path.join(HERE, 'xlsx_recalc.ps1'), '-Path', src, '-Out', dst]
    if _px:
        cmd += ['-App', _px]
    rc, out, err = run_capture(cmd, timeout=300)
    sys.stdout.write(out)
    sys.stderr.write(err)
    if rc != 0:
        print('RECALC_FAIL（受限沙箱/没装 Excel）；可改走 Kit：libreoffice --convert-to 不重算公式缓存，只能人工复核')
        return 4
    print('RECALCED -> ' + dst)
    return 0


def cmd_setup(argv):
    """一键补依赖：--core 装核心档六包（含 pymupdf）；默认装 PDF 扩展档。转调 setup_pdf.ps1（先探现成库，齐即跳过下载）。"""
    ps = os.path.join(HERE, 'setup_pdf.ps1')
    cmd = PS_HEAD + ['-File', ps]
    if argv and argv[0] == '--core':
        cmd += ['-Core']
    # 第 10 份外部评测 F6：装包落点是「当前解释器」的 site-packages——宿主捆绑解释器是共享资产，
    # 评测机一轮扩展档积累约 425MB 用户站却零提示。开口先讲影响面，并给隔离路线（不改行为）。
    sys.stderr.write('NOTE setup 把包装进当前解释器的 site-packages（宿主捆绑解释器为多会话共享，重复扩展会积累数百 MB）。\n'
                     '     想隔离：pip install --target <目录> -r requirements-pdf.txt，再把 DOC_WORK_LIBS 指到该目录（doctor 认它）。\n')
    rc, out, err = run_capture(cmd, timeout=1800)
    sys.stdout.write(out)
    sys.stderr.write(err)
    if rc != 0:
        blob = ((err or '') + (out or '')).lower()
        if 'running scripts is disabled' in blob:
            # 装机实测 P1-1：策略拦截曾被误诊成「三源皆败多为网络」——一条请求都没发。
            # 本版本子脚本已一律自带 Bypass，仍被拦说明是组策略（MachinePolicy）锁死，进程级参数也压不过它。
            sys.stderr.write('SETUP_FAIL rc=%s——PowerShell 执行策略被组策略锁死（running scripts is disabled），不是网络问题。'
                             '退路：查 Set-ExecutionPolicy -Scope AllUsersMachine 是否被锁定，或按 requirements.txt / requirements-pdf.txt 用 python -m pip 手工补。\n' % rc)
        else:
            sys.stderr.write('SETUP_FAIL rc=%s——三源皆败多为网络/代理；退路是按 requirements.txt / requirements-pdf.txt 手工 pip\n' % rc)
    return rc


SWEEP_PLUGIN = 'dsh-plugin-doc-work'


def _sweep_plan(home, cache):
    """清场判定的唯一实现：返回 (owned, kept, absent)。三处目标都只认「戳认主」——
    技能副本必须有 .dsh-plugin-stamp.json 且 plugin==本包；无戳/戳不认主＝用户自己的东西，
    保留并出声（与封装层 uninstallSweep 同一护栏、同一原则，第 11 份外部评测 P3 补归属）。"""
    targets = [('skill-copy', os.path.join(home, 'skills', 'doc-work')),
               ('heartbeat', os.path.join(home, SWEEP_PLUGIN)),
               ('cache', cache)]
    owned, kept, absent = [], [], []
    for label, p in targets:
        if not os.path.isdir(p):
            absent.append('%s %s' % (label, p))
            continue
        if label == 'skill-copy':
            sp = os.path.join(p, '.dsh-plugin-stamp.json')
            plugin = None
            try:
                plugin = json.load(open(sp, encoding='utf-8')).get('plugin')
            except Exception:
                plugin = None
            if plugin != SWEEP_PLUGIN:
                why = '无戳' if not os.path.exists(sp) else ('戳不认主(plugin=%s)' % plugin)
                kept.append('%s %s（%s，保留不动）' % (label, p, why))
                continue
        owned.append((label, p))
    return owned, kept, absent


def cmd_sweep(argv):
    """卸载清场（第 11 份外部评测建议 2）：当前宿主（DSH 0.3.0-rc.3 实测）的停用/卸载链
    不会回调 apply 返回的析构，材料化副本/心跳/缓存会留无主残骸——本命令把清理变成一条可跑的指令。
    缺省 dry-run 只列清单（三相纪律：破坏性动作先 dry-run），--yes 才删；只删戳认主的目录。
    pip --user 装的库是共享资源不清（README 卸载节给 pip uninstall 指路）。
    --home/--cache 为测试与非常规落点开口（名册 selftest 用合成假树验判定）。"""
    yes = '--yes' in argv
    def _opt(name, dflt):
        return argv[argv.index(name) + 1] if name in argv and argv.index(name) + 1 < len(argv) else dflt
    home = _opt('--home', os.environ.get('DSH_HOME') or os.path.join(os.path.expanduser('~'), '.dsh'))
    cache = _opt('--cache', os.path.join(os.path.expanduser('~'), '.cache', 'doc-work'))
    owned, kept, absent = _sweep_plan(home, cache)
    print('SWEEP scanned=%d owned=%d kept=%d absent=%d' % (3, len(owned), len(kept), len(absent)))
    for line in kept:
        print('KEEP  ' + line)
    for line in absent:
        print('ABSENT ' + line)
    for label, p in owned:
        if yes:
            try:
                shutil.rmtree(p)
                print('DELETED %s %s' % (label, p))
            except Exception as e:
                print('FAIL  %s %s 删除失败: %s（可能被 Office 占用，关掉再跑或重启后手删）' % (label, p, str(e)[:80]))
                return 1
        else:
            print('DRY   %s %s（--yes 才删）' % (label, p))
    if not yes and owned:
        print('DRY-RUN 未写未删：核对清单后加 --yes')
    if owned or kept:
        print('NOTE pip --user 装进解释器的库不在清场范围（共享资源），指路: python -m pip uninstall -r requirements-pdf.txt')
    return 0


def cmd_pptx_spec(argv):
    src = _need(argv[0])
    if not src.lower().endswith(('.pptx', '.potx')):
        sys.stderr.write('pptx-spec 要的是 .pptx/.potx（.ppt 先用 PowerPoint 另存为 .pptx）\n')
        return 2
    return cmd_pass('pptx_probe.py', argv)


def cmd_pptx_check(argv):
    src = _need(argv[0])
    if not src.lower().endswith(('.pptx', '.potx')):
        sys.stderr.write('pptx-check 要的是 .pptx/.potx\n')
        return 2
    return cmd_pass('pptx_check.py', _inject_app(argv, 'ppt'))


def cmd_pptx_fill(argv):
    if len(argv) < 2:
        sys.stderr.write('用法: docwk.py pptx-fill CONTENT.json OUT.pptx [--template T.pptx] [--dry-run]\n')
        return 2
    for i, label in ((0, 'CONTENT.json'),):
        if not os.path.exists(argv[i]):
            sys.stderr.write('找不到 %s: %s\n' % (label, argv[i]))
            return 2
    return cmd_pass('pptx_fill.py', argv)


def cmd_pptx_render(argv):
    """PPT 渲图：pptx→pdf（Kit）→ 只渲指定页。默认不整册渲，防止"逐页读图"又回来。"""
    src = _need(argv[0])
    out = argv[argv.index('--out') + 1] if '--out' in argv else None
    if not out:
        sys.stderr.write('需要 --out 目录\n')
        return 2
    os.makedirs(out, exist_ok=True)
    pages = argv[argv.index('--pages') + 1] if '--pages' in argv else '1'
    node, kit = _first(NODE_CANDIDATES), _first(KIT_CANDIDATES)
    if not node or not kit:
        print('找不到 Kit；PPT 渲图不可用')
        return 4
    tmp = tempfile.mkdtemp(prefix='docwk_pptx_')
    pdf = os.path.join(tmp, 'deck.pdf')
    try:
        rc1, o1, e1 = run_capture([node, kit, 'convert', '--input', src, '--output', pdf], timeout=300)
        if rc1 != 0:
            sys.stderr.write(o1 + e1 + '\n')
            print('CHANNEL=none（Kit convert 失败）')
            return 4
        rc2 = _kit_render_to(out, node, kit, pdf, pages, 'pptx')
        print('CHANNEL=kit-pptx-pdf（只渲了 %s 页；PPT 版式真值优先用 PowerPoint COM 导出比对）' % pages if rc2 == 0
              else 'CHANNEL=kit-pptx-pdf 未产出足额页图（退 3；原因见上面 render 错误行与 PNG=n/n）')
        return rc2
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def cmd_lint(argv):
    # 参数透传：自用副本的布局是「文档与脚本分两处」，不带 --skill/--scripts 就找不到 SKILL.md（实测 FileNotFoundError）
    rc, out, err = run_capture([PY, os.path.join(HERE, 'skill_lint.py')] + list(argv))
    sys.stdout.write(out)
    sys.stderr.write(err)
    return rc


def cmd_quick(argv):
    r"""一键轻通道（两档姿态里的「轻档」）：转换/探型类任务一次调用打完，模型零现场拼步骤。

    quick IN.pdf OUT.docx   PDF→Word 秒转：判型（文本层/扫描件/读不动）→ pdf2docx → 产物抽验 → 3 行收口
    quick IN.docx           只读探型 3 行（spec 计数 + check 红绿汇总），零写入
    退码：0 成；2 用法/输入；3 读不动（加密/坏得彻底）；5 扫描件（无文本层，OCR 超范围——报用户，别现场试错）
    重任务（套模板/页码目录回填/要过审交付/多节排版）禁用本命令——回 SKILL.md 四段全流程。
    """
    import re as _re, time as _t
    if len(argv) < 1 or argv[0] in ('-h', '--help'):
        print(cmd_quick.__doc__)
        return 0 if argv else 2
    src = _need(argv[0])
    ext = os.path.splitext(src)[1].lower()
    libs = _pylibs()
    if libs and libs not in sys.path:
        sys.path.insert(0, libs)
    if ext == '.pdf':
        if len(argv) < 2:
            sys.stderr.write('用法: docwk.py quick IN.pdf OUT.docx\n')
            return 2
        out = argv[1]
        try:
            import pymupdf
        except ImportError:
            try:
                import fitz as pymupdf
            except ImportError:
                sys.stderr.write(_libs_hint('pymupdf') + '；当前库目录: %s。quick 拒跑（判型要靠它读文本层）。\n' % (libs or '解释器 site-packages'))
                return 3
        try:
            doc = pymupdf.open(src)
            n = doc.page_count
            chars = [len(_re.sub(r'\s+', '', doc[i].get_text() or '')) for i in range(min(n, 8))]
            doc.close()
        except Exception as pe:
            print('QUICK FAIL 读不动: %s: %s' % (type(pe).__name__, str(pe)[:160]))
            print('连容错最强的 pymupdf 都开不了——加密/彻底损坏属超范围，报用户换原件，别再试。）')
            return 3
        if sum(chars) == 0:
            print('QUICK SCANNED pages=%d 前%d页字数=%s' % (n, len(chars), chars))
            print('无文本层＝扫描件。本机 OCR 可用（rapidocr 常驻，实测 10s/页）：确认要抽文本就跑 docwk.py ocr；要版面重建/手写识别仍属超范围，报用户。')
            print('（硬转只会出空壳 docx——历史上扫描件曾空转 40 分钟，判型就是为了不再发生这事。）')
            return 5
        t0 = _t.time()
        rc = cmd_pdf2docx([src, out])
        if rc != 0:
            return rc
        kb = os.path.getsize(out) // 1024 if os.path.exists(out) else 0
        # 生成器的 pPr 定序是机械脏（实测 pdf2docx 产物多处违规）——产物是全新副本，直接修
        run_capture([PY, os.path.join(HERE, 'ooxml_normalize.py'), out], timeout=120)
        rc2, o2, _e2 = run_capture([PY, os.path.join(HERE, 'docwk.py'), 'check', out], timeout=120)
        m = _re.search(r'FAIL 合计 (\d+)', o2)
        nw = len([l for l in (o2 or '').splitlines() if l.startswith('WARN')])
        print('QUICK ok: pages=%d 文本层=有 用时=%.1fs → %s (%dKB)' % (n, _t.time() - t0, os.path.basename(out), kb))
        if not m:                      # check 崩了不吞——曾把 ValueError 报成 FAIL=? 骗过 quick
            print('产物抽验: check 未出结论（rc=%s），别当转换成功：' % rc2)
            for l in (o2 + _e2).strip().splitlines()[-3:]:
                print('  ' + l[:140])
            return 1
        print('产物抽验: FAIL=%s WARN=%d（check 全量可追跑；速转场景不必逐页渲图）' % (m.group(1), nw))
        print('如需「保版式逐段改」：回 formats/pdf.md「执行 B」六步，那才是重档。')
        return 0
    if ext == '.docx':
        sp = os.path.join(tempfile.gettempdir(), 'docwk_quick_spec.json')   # 不落 '-' 野文件（曾在当前目录乱生成）
        rc1, o1, e1 = run_capture([PY, os.path.join(HERE, 'docwk.py'), 'spec', src, '-o', sp], timeout=120)
        try:
            os.remove(sp)
        except OSError:
            pass
        rc2, o2, e2 = run_capture([PY, os.path.join(HERE, 'docwk.py'), 'check', src], timeout=180)
        sc = _re.search(r'SCANNED ([^\n]+)', o1)
        mf = _re.search(r'FAIL 合计 (\d+)', o2)
        warns = [l for l in (o2 or '').splitlines() if l.startswith('WARN')]
        print('QUICK docx: %s' % (sc.group(1) if sc else '(spec 计数缺失 rc=%s)' % rc1))
        print('QUICK check: FAIL=%s WARN=%d 输入未写动' % (mf.group(1) if mf else '?', len(warns)))
        for l in warns[:3]:
            print('  %s' % l[:120])
        return 0 if (mf and mf.group(1) == '0') else 1
    sys.stderr.write('quick 现支持 .pdf（转 Word）与 .docx（探型）；其它格式回路由表走对应行\n')
    return 2

def _scratch_root():
    r"""名册裸 venv 的可写落点：DOC_WORK_TMP → 环境变量 TEMP/TMP/TMPDIR（须绝对路径且存在）→ 用户目录缓存。

    **绝不用 tempfile.gettempdir()**：整套临时变量都被剥掉时（宿主子进程 env 剥离的已知形态，见工作区
    文档\官方反馈-SystemDrive杂物目录.md）它会退回当前目录，等于把 venv 建到用户的项目根上——
    v0.1.8 首版就踩了这条，落点改完当天工作区根长出一个 doc-work-regress。全落空才回退技能目录内
    _tmp（v0.1.7 老行为）：宁可脏技能目录，也不脏用户的目录树。"""
    for p in _env_paths('DOC_WORK_TMP'):
        if os.path.isdir(p):
            return p
    for k in ('TEMP', 'TMP', 'TMPDIR'):
        v = os.environ.get(k)
        if v and os.path.isabs(v) and os.path.isdir(v):
            return v
    up = os.environ.get('USERPROFILE') or os.environ.get('HOME') or ''
    if up and os.path.isabs(up):
        c = os.path.join(up, '.cache', 'doc-work')
        try:
            os.makedirs(c, exist_ok=True)
            return c
        except Exception:
            pass
    return os.path.join(SKILL_DIR, '_tmp')

def _venv_python():
    r"""裸解释器替身：从当前解释器开一个不带 site-packages 的 venv（--without-pip，秒级到十几秒）。
    外部评测 P1-4 的机器形态就是「PATH 上的 python 是裸的」，名册要用它复现，建一次跨格复用。
    两处修（第五轮复测附带观察）：
      ① 落点挪出技能物化目录——落在 SKILL_DIR/_tmp 时插件升级整目录替换，会把跨格复用的 venv
         拆成半成品，后续步骤挂在 rc=106 No pyvenv.cfg file；改系统临时目录并按技能目录取键，
         免得多份副本（发布版/自用副本）互踩。
      ② 复用前必须验活——旧写法只判 python.exe 在不在，坏 venv 会被直接交给下一步。"""
    import hashlib
    key = hashlib.md5(os.path.abspath(HERE).encode('utf-8')).hexdigest()[:8]
    d = os.path.join(_scratch_root(), 'doc-work-regress', 'barevenv-' + key)
    exe = os.path.join(d, 'Scripts', 'python.exe') if os.name == 'nt' else os.path.join(d, 'bin', 'python')

    def _alive():
        if not (os.path.exists(exe) and os.path.exists(os.path.join(d, 'pyvenv.cfg'))):
            return False
        try:
            return subprocess.run([exe, '-c', 'pass'], capture_output=True, timeout=120).returncode == 0
        except Exception:
            return False

    if _alive():
        return exe
    shutil.rmtree(d, ignore_errors=True)
    p = subprocess.run([PY, '-m', 'venv', '--without-pip', d], capture_output=True, timeout=600)
    if not _alive():
        raise RuntimeError('建裸 venv 失败（建完仍起不来）: %s ｜venv 回显: %s' % (d, (p.stderr or b'').decode('utf-8', 'ignore')[:200]))
    return exe


def cmd_regress(argv):
    """名册回归：历史翻车样本×判据矩阵（名册 scripts/regress_manifest.json，样本 fixtures/）。

    触发规则——只在改 doc-work 本身时跑（改前 --full 留基线、改后 --full 对账）；日常文档任务不跑。
    quick 档（默认）不碰 Office COM；full 档含整册端到端；--cell ID 只跑一格。
    每格可写 requires.caps（word / kit / soffice / pymupdf / pdf2docx / rapidocr …）：
    本机没那条通道或缺样本即 SKIP 并说明原因，不判红——换台机器跑名册不该满屏假红。
    判据一律 contains/退码/体积，不存像素金标——Word 升级、时间戳漂移不会把名册搞成假红。
    """
    import time as _t, re as _re
    tier, only, strict = "quick", None, False
    i = 0
    while i < len(argv):
        a = argv[i]
        if a in ('-h', '--help'):
            print("用法: docwk.py regress [--quick|--full] [--cell ID] [--strict]")
            print("名册: %s；样本: %s" % (os.path.join(HERE, 'regress_manifest.json'), _fixtures_dir()))
            return 0
        if a == '--full': tier = 'full'
        elif a == '--quick': tier = 'quick'
        elif a == '--strict': strict = True
        elif a == '--cell':
            i += 1
            only = argv[i]
        i += 1
    mf = os.path.join(HERE, 'regress_manifest.json')
    if not os.path.exists(mf):
        sys.stderr.write('缺名册: %s\n' % mf)
        return 2
    FIX = _fixtures_dir()
    tmp_root = os.path.join(_tmp_dir(), 'regress')
    cells = json.load(open(mf, encoding='utf-8'))['cells']
    ran = green = 0
    reds, skips = [], []
    for cell in cells:
        if only and cell['id'] != only:
            continue
        if cell['tier'] == 'full' and tier != 'full':
            continue   # full 档＝quick 全格＋COM 格，改前/改后对账要看满五格
        blob = json.dumps(cell, ensure_ascii=False)
        missing = sorted({p.split('/', 1)[1] for p in set(_re.findall(r'\{FIX\}/[\w.\-]+', blob))
                         if not os.path.exists(os.path.join(FIX, p.split('/', 1)[1]))})
        if missing:
            skips.append('%s 缺样本 %s（仓库内跑 tools/make_fixtures.py 重生成；安装副本应随包带样本，缺了报上游）' % (cell['id'], ','.join(missing)))
            continue
        lack = [c for c in (cell.get('requires') or {}).get('caps', []) if not _cap_retry(c)]
        if lack:
            # SKIP 得能自查（外部评测 P2-3：谎报缺能力会把人赶去装已有依赖）
            skips.append('%s 缺能力 %s（本机没这条通道/库；自查: docwk.py doctor 看 PYLIBS 逐库行与 WORD_COM，'
                         '装法见 README 依赖矩阵或 docwk.py setup）' % (cell['id'], ','.join(lack)))
            continue
        ran += 1
        t0 = _t.time()
        cell_ok, why = True, ''
        tmpd = os.path.join(tmp_root, cell['id'])
        shutil.rmtree(tmpd, ignore_errors=True)   # 一格一目录、每格清一次：步骤之间要能接力上一步的产物
        os.makedirs(tmpd, exist_ok=True)          # （旧写法每步清一次，normalize→复验这类链式判据拿不到文件）
        for n, st in enumerate(cell['steps']):
            def expand(x):
                if isinstance(x, list):
                    return [expand(y) for y in x]
                # {PY} 给要指名解释器的格子用（裸 venv 那格拿它当「齐库解释器」）
                return (x.replace('{FIX}', FIX).replace('{TMP}', tmpd).replace('{PY}', PY)
                        if isinstance(x, str) else x)
            c = st['cmd']
            if isinstance(c, str):
                cmd2 = [PY, os.path.join(HERE, 'docwk.py'), c]
            elif c[0] == 'pyliteral':   # 绕过启动器直跑某脚本（字节码卫生格：验 docwk.py 自身的禁用位）
                cmd2 = [PY, os.path.join(HERE, c[1])] + expand(list(c[2:]))
            elif c[0] == 'venvpy':     # 裸解释器替身：临时 venv 的 site-packages 是空的（外部评测 P1-4 的机器形态）
                cmd2 = [_venv_python()] + [os.path.join(HERE, c[1])] + expand(list(c[2:]))   # 共享一个裸 venv，跨步骤复用
            elif c[0] == 'pwsh':
                cmd2 = PS_HEAD + ['-File', os.path.join(HERE, c[1] + '.ps1')] + expand(list(c[2:]))
            else:
                cmd2 = [PY, os.path.join(HERE, 'docwk.py')] + expand(list(c))
            step_cwd = expand(st['cwd']) if st.get('cwd') else None   # 步骤级 cwd（缺陷 A 的相对路径判据格要用）
            step_env = {k: expand(v) for k, v in (st.get('env') or {}).items()}   # 步骤级环境变量
            rc, out, err = run_capture(cmd2, cwd=step_cwd, timeout=300, extra_env=step_env)
            text = out + err
            if rc != st.get('exit', 0) and _com_flaky(text):
                # Word/COM 偶发 80080005（服务器运行失败）：同一步重试一次再判定，重试过要在账上留痕
                text = text + ' [FLAKY-COM] 命中 COM 瞬时错误，已重试一次'
                _t.sleep(4)
                rc, out, err = run_capture(cmd2, cwd=step_cwd, timeout=300)
                text = out + err + '\n[RETRIED]'
            want = st.get('exit', 0)
            ok = (rc == want)
            if ok:
                for s in st.get('contains', []):
                    if s not in text:
                        ok = False
                        why = '步骤%d 缺判据「%s」（rc=%s）' % (n + 1, s, rc)
                        break
            if ok:
                for s in st.get('not', []):
                    if s in text:
                        ok = False
                        why = '步骤%d 命中禁止串「%s」' % (n + 1, s)
                        break
            if ok and st.get('no_pycache'):   # 步后断言：技能树内零 __pycache__/.pyc（12-15 外部验收问题3 防回潮）
                hits = []
                for root in (SKILL_DIR, HERE):
                    for dp, dn, fns in os.walk(root):
                        found = '__pycache__' in dn or any(x.endswith('.pyc') for x in fns)
                        dn[:] = [d for d in dn if d not in ('_tmp', '.git', 'fixtures', 'tools', '.github', '__pycache__')]
                        if found:
                            hits.append(os.path.relpath(dp, SKILL_DIR))
                if hits:
                    ok = False
                    why = '步骤%d 跑完技能树长出字节码: %s' % (n + 1, '; '.join(sorted(set(hits))[:4]))
            if ok and st.get('file_contains'):
                p, needle = st['file_contains'].split('::', 1)
                p = expand(p)
                try:
                    body = open(p, encoding='utf-8').read()
                except Exception as fe:
                    ok = False
                    why = '步骤%d 产物读不动: %s' % (n + 1, fe)
                if ok and needle not in body:
                    ok = False
                    why = '步骤%d 产物缺关键词「%s」' % (n + 1, needle)
            if ok and st.get('no_file'):
                p = expand(st['no_file'])
                if os.path.exists(p):
                    ok = False
                    why = '步骤%d 不该产出文件却有: %s' % (n + 1, os.path.basename(p))
            if ok and st.get('min_kb'):
                p, kb = st['min_kb'].split('=')
                p = expand(p)
                if not (os.path.exists(p) and os.path.getsize(p) >= int(kb) * 1024):
                    ok = False
                    why = '步骤%d 产物缺失或体积不足 %sKB' % (n + 1, kb)
            if not ok:
                cell_ok = False
                if not why:
                    why = '步骤%d rc=%s（期望 %s）尾行: %s' % (n + 1, rc, want, (text.strip().splitlines() or ['(空)'])[-1][:240])
                break
        dt = _t.time() - t0
        if cell_ok:
            green += 1
            print('GREEN %-16s %s (%.0fs)' % (cell['id'], cell['desc'], dt))
        else:
            reds.append(cell['id'])
            print('RED   %-16s %s —— %s' % (cell['id'], cell['desc'], why))
    for s in skips:
        print('SKIP  %s' % s)
    print('---- 名册 cells=%d 绿=%d 红=%d 跳过=%d 档=%s' % (ran, green, len(reds), len(skips), tier))
    if only and ran == 0:
        sys.stderr.write('--cell %s 不在名册（或档位不符）\n' % only)
        return 1
    if reds or ran == 0:
        if ran == 0:
            sys.stderr.write('一格都没跑上：先备齐 fixtures 与依赖通道（README 依赖矩阵）\n')
        return 1
    if skips:
        print('---- 跳过的格本机跑不了：%s' % ('--strict 下会算红' if strict else '补齐依赖或样本后再跑；--strict 可强制判红'))
        return 1 if strict else 0
    return 0

def _measure_pass(script, argv, usage):
    """word-measure / pptx-measure 入口别名（外部评测 P2-3）：名册有自己的 runner，
    用户/模型照路由表手敲却只能直调 .ps1 还要自己记得 Bypass——入口统一转调并兜参数。"""
    if not argv or argv[0].startswith('-'):
        sys.stderr.write(usage + '\n')
        return 2
    args = ['-Path', _need(argv[0])]
    i = 1
    while i < len(argv):
        a = argv[i]
        if a in ('--app', '--keys', '--pidfile') and i + 1 < len(argv):
            # 第 10 份外部评测 F2：曾写成 {...}[a] + [argv[i+1]]（str+list 必抛 TypeError，带任一参即崩）
            args += [{'--app': '-App', '--keys': '-Keys', '--pidfile': '-PidFile'}[a], argv[i + 1]]
            i += 2
        else:
            args.append(a)          # 其余原样透传（-Tol 之类 ps1 参数直接写）
            i += 1
    rc, o, e = run_capture(PS_HEAD + ['-File', os.path.join(HERE, script + '.ps1')] + args, timeout=300)
    sys.stdout.write(o)
    sys.stderr.write(e or '')
    return rc


def cmd_word_measure(argv):
    return _measure_pass('word_measure', argv, '用法: docwk.py word-measure IN.docx [--app PROGID] [--keys "一、,二、"]')


def cmd_pptx_measure(argv):
    return _measure_pass('pptx_measure', argv, '用法: docwk.py pptx-measure IN.pptx [--app PROGID] [-Tol 2.0]')


ROUTES = {
    'spec': cmd_spec, 'check': cmd_check, 'normalize': cmd_normalize, 'render': cmd_render, 'wps-convert': cmd_wps_convert,
    'toc-from-pdf': lambda a: _toc_from_pdf(a),
    'toc-patch': lambda a: cmd_pass('toc_patch.py', a),
    'pdf': lambda a: cmd_pass('pdf_probe.py', a),
    'pdf-render': cmd_pdf_render,
    'ocr': lambda a: cmd_pass('ocr_doc.py', a),
    'fill': lambda a: _fill(a),
    'pdf2docx': cmd_pdf2docx,
    'pptx-spec': cmd_pptx_spec,
    'pptx-check': cmd_pptx_check,
    'pptx-fill': cmd_pptx_fill,
    'pptx-render': cmd_pptx_render,
    'xlsx-spec': cmd_xlsx_spec,
    'xlsx-check': cmd_xlsx_check,
    'xlsx-recalc': cmd_xlsx_recalc,
    'word-measure': cmd_word_measure,
    'pptx-measure': cmd_pptx_measure,
    'doctor': cmd_doctor,
    'images': lambda a: cmd_pass('ref_images.py', a),
    'selftest': cmd_selftest, 'lint': cmd_lint, 'regress': cmd_regress, 'quick': cmd_quick, 'setup': cmd_setup,
    'sweep': cmd_sweep,
}


# 不需要位置参数的子命令；其余子命令空参必须打 usage，不能泄漏内部异常（外部评测 P2-1）
NO_ARG_SUBS = ('doctor', 'selftest', 'lint', 'regress', 'setup', 'sweep')


def _usage_of(sub):
    """从顶部 docstring 的「子命令」清单里取这行原样回显，避免两处用法说明各写一遍漂掉。"""
    for ln in (__doc__ or '').splitlines():
        s = ln.strip()
        if s.startswith(sub + ' ') or s.startswith(sub + '  '):
            return 'docwk.py ' + s
    return 'docwk.py %s <参数…>' % sub


def main(argv):
    _ensure_interpreter()
    if len(argv) < 2 or argv[1] in ('-h', '--help'):
        print(__doc__)
        print('子命令: ' + ', '.join(sorted(ROUTES)))
        return 0 if len(argv) > 1 else 2
    sub = argv[1]
    if sub in ('-h', '--help'):
        print(__doc__)
        return 0
    if sub not in ROUTES:
        sys.stderr.write('未知子命令: %s（可用: %s）\n' % (sub, ', '.join(sorted(ROUTES))))
        return 2
    args = argv[2:]
    if sub not in NO_ARG_SUBS and not any(not a.startswith('-') for a in args):
        # 空参以前退到 _need(argv[0]) 抛 IndexError，退码对但话不说清（外部评测 P2-1：14/20 路）
        sys.stderr.write('%s 缺参数。用法: %s\n完整说明: docwk.py --help\n' % (sub, _usage_of(sub)))
        return 2
    if args and args[0] in ('-h', '--help'):
        # 外部评测 P3：以前 setup --help 只回全局帮助，看不出它有自己的 --core/--pdf 开关
        print('用法: ' + _usage_of(sub))
        print('（全局说明: docwk.py --help）')
        return 0
    return ROUTES[sub](args)


if __name__ == '__main__':
    try:
        sys.exit(main(sys.argv))
    except KeyboardInterrupt:
        sys.exit(130)
    except SystemExit:
        raise
    except ModuleNotFoundError as e:
        # 缺库不是脚本 bug，别把人往「记未修项」上带（外部评测 P1-4 附带：裸解释器一路撞墙才知道）
        if e.name in CORE_MODULES:
            sys.stderr.write('缺库 %s（本解释器 %s 没有它）。两条修路：docwk.py setup --core 一键补依赖（补一次即齐）；'
                             '或改用启动器 powershell -NoProfile -ExecutionPolicy Bypass -File scripts/docwk.ps1 <子命令>（捆绑解释器优先）。\n'
                             % (e.name, sys.executable))
            sys.exit(2)
        sys.stderr.write('缺模块 %s: %s\n' % (e.name, e))
        sys.exit(2)
    except Exception as e:
        sys.stderr.write('docwk 失败: %s: %s\n先用 docwk.py --help 看用法；这是脚本 bug 的话记进任务档案的未修项，别写成新的一条坑。\n'
                         % (type(e).__name__, e))
        sys.exit(2)
