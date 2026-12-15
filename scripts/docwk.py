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
  normalize IN.docx [--fix]                      查/修 OOXML 子元素定序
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
  images REF.docx -o 目录 [--min-px N]           抽图 + 图注对照
  selftest                                       用生成样本验证断言真的会咬人
  lint [--skill 目录] [--scripts 目录] [--private]  技能自身守门（= skill_lint.py；参数原样透传）
  regress [--quick|--full] [--cell ID]             名册回归：历史翻车样本×判据矩阵（改 doc-work 必附输出）
  quick IN.pdf OUT.docx | quick IN.docx              轻档一键：判型→转换/探型→3 行收口（重任务禁用，见 §0 两档）
  setup [--core|--pdf]                 一键补依赖：--core 装核心档六包（含 pymupdf）；默认装 PDF 扩展档

退出码：0 通过；1 断言失败；2 用法/输入错；3 渲染不出图；4 Word/COM 不可用（已尝试降级）；5 扫描件超范围（quick 判型）
"""
import os, sys, json, subprocess, tempfile, shutil
# 2026-12-15 外部验收问题3：顶层 import verify_format/docx_helpers 会在技能目录写 __pycache__——本进程起禁用字节码，
# 并写进环境让 run_capture 派生的子脚本进程（xlsx_check 等）一并继承，否则只挡住入口、子进程照污染。
sys.dont_write_bytecode = True
os.environ['PYTHONDONTWRITEBYTECODE'] = '1'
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


PS_SHELL = shutil.which('pwsh') or shutil.which('powershell') or 'pwsh'   # 只有 5.1 的机器别硬要求 pwsh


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


def run_capture(cmd, cwd=None, timeout=180):
    """跑外部命令。中文输出按 utf-8 试、失败退 gbk——Windows 控制台默认 GBK，
    父进程硬解会抛 UnicodeDecodeError 且异常落在 reader 线程里，看着像卡住。"""
    env = dict(os.environ, PYTHONIOENCODING='utf-8')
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


def _has_word_com():
    """Word COM 是否可用（受限沙箱会禁跨进程 RPC）；同一次进程内只测一次。"""
    if 'word' in _CAPS:
        return _CAPS['word']
    ok = False
    if os.name == 'nt':
        try:
            rc, out, err = run_capture([PS_SHELL, '-NoProfile', '-Command',
                                        'try{$w=New-Object -ComObject Word.Application;$v=$w.Version;$w.Quit();'
                                        '[System.Runtime.InteropServices.Marshal]::ReleaseComObject($w)|Out-Null;'
                                        'Write-Output ("WORD="+$v)}catch{Write-Output "NOWORD"}'], timeout=90)
            ok = rc == 0 and 'WORD=' in out
        except Exception:
            ok = False
    _CAPS['word'] = ok
    return ok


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


def _cap(name):
    r"""名册 requires.caps 用：某通道/某库在这台机器上到底有没有。
    支持 'a|b' 写法——满足任一即可（例：'kit|pymupdf' 表示有任一把 PDF→PNG 的尺子）。"""
    if '|' in name:
        return any(_cap(x) for x in name.split('|') if x)
    if name in ('word', 'word_com', 'office_com'):
        return _has_word_com()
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
    if name == 'python_docx':
        return _has_module('docx')
    return _has_module(name)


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
        rows.append(('NOTE', '没有 PAGE 域', '无页码；需要页码就补页脚域'))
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
        rc, o, e = run_capture([PS_SHELL, '-NoProfile', '-File', os.path.join(HERE, 'xlsx_recalc.ps1'),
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
    src = _need(argv[0])
    rc, out, err = run_capture([PY, os.path.join(HERE, 'ooxml_normalize.py'), src] + (['--fix'] if '--fix' in argv else ['--check']))
    sys.stdout.write(out)
    sys.stderr.write(err)
    return rc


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
    if os.environ.get('DOCWK_FORCE_KIT') == '1':
        rc, o, e = 4, '', ''      # 自检/受限沙箱可用：跳过 Word，直接验降级通道
    else:
        rc, o, e = run_capture([PS_SHELL, '-NoProfile', '-File', ps1, '-Path', src, '-Pages', pages, '-OutDir', out,
                                  '-PyExe', PY], timeout=300)
        sys.stdout.write(o)
        if rc == 0:
            print('CHANNEL=word')
            return 0
    if rc == 3:
        # Word 打开了（word_pagepng 已打 WORD_PAGES=），图数不足≠COM不可用——不许谎报降级
        # （核查过：--pages 1,2 超页时曾谎报 CHANNEL=kit，白跑一趟还红）
        print('CHANNEL=word（Word 可用但图数不足：对照上面 WORD_PAGES 收敛 --pages，或查光栅化一步（Kit / PyMuPDF））')
        return 3
    if rc == 2:
        return 2
    # COM 不可用（没装 Office 或沙箱受限）→ 降级通道：Kit 优先，其次系统 LibreOffice + 光栅化
    node, kit, soff = _first(NODE_CANDIDATES), _first(KIT_CANDIDATES), _soffice()
    if not (node and kit) and not soff:
        print('CHANNEL=none（Word 不可用，且没找到 Kit / LibreOffice——装任一个，见 README 依赖矩阵）')
        return 4
    tmp = tempfile.mkdtemp(prefix='docwk_')
    pdf = os.path.join(tmp, 'conv.pdf')
    try:
        if node and kit:
            rc1, o1, e1 = run_capture([node, kit, 'convert', '--input', src, '--output', pdf], timeout=300)
            if rc1 == 0 and os.path.exists(pdf):
                rc2, o2, e2 = run_capture([node, kit, 'render', '--input', pdf, '--output-dir', out, '--pages', pages], timeout=300)
                sys.stdout.write(o2)
                print('CHANNEL=kit（Word 不可用，已降级；线宽/灰线与 Word 可能有差，须写进交付说明）')
                return 0 if rc2 == 0 else 3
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
    """Excel COM 是否可用（与 Word 同理探 Excel.Application；同一次进程内只测一次）。名册 excel 格用。"""
    if 'excel' in _CAPS:
        return _CAPS['excel']
    ok = False
    if os.name == 'nt':
        try:
            rc, out, err = run_capture([PS_SHELL, '-NoProfile', '-Command',
                                        'try{$x=New-Object -ComObject Excel.Application;$v=$x.Version;$x.Quit();'
                                        '[System.Runtime.InteropServices.Marshal]::ReleaseComObject($x)|Out-Null;'
                                        'Write-Output ("EXCEL="+$v)}catch{Write-Output "NOEXCEL"}'], timeout=90)
            ok = rc == 0 and 'EXCEL=' in out
        except Exception:
            ok = False
    _CAPS['excel'] = ok
    return ok


def cmd_doctor(argv):
    """一次性把「这个会话能用哪条通道」测出来——文档说不清，因为沙箱模式每次都可能不同。"""
    import json
    res = {}
    node, kit, soff = _first(NODE_CANDIDATES), _first(KIT_CANDIDATES), _soffice()
    libs = _pylibs()
    res['kit_cli'] = kit
    res['doc_pylibs'] = libs
    res['soffice'] = soff
    # Word COM：5 秒级试探，失败即通道受限
    try:
        rc, out, err = run_capture([PS_SHELL, '-NoProfile', '-Command',
                                    '$ErrorActionPreference="Stop"; Get-Process WINWORD -EA SilentlyContinue | Stop-Process -Force;'
                                    'try{$w=New-Object -ComObject Word.Application;$v=$w.Version;$w.Quit();'
                                    '[System.Runtime.InteropServices.Marshal]::ReleaseComObject($w)|Out-Null;'
                                    'Write-Output ("WORD="+$v)}catch{Write-Output ("WORDFAIL="+$_.Exception.Message)}'
                                    'finally{Get-Process WINWORD -EA SilentlyContinue | Stop-Process -Force}'], timeout=120)
        res['word_com'] = 'ok ' + (out.strip().split('WORD=')[-1] if 'WORD=' in out else 'unknown') if 'WORD=' in out else 'blocked'
        res['word_detail'] = (out + err).strip()[:120]
    except Exception as e:
        res['word_com'] = 'error'
        res['word_detail'] = str(e)[:120]
    res['pdf_libs'] = [m for m in ('pymupdf', 'pdf2docx', 'pypdf', 'rapidocr') if _cap(m)]
    print('WORD_COM = ' + res['word_com'])
    print('KIT      = ' + ('ok ' + os.path.basename(kit) if (node and kit) else 'missing（DSH 自带；非 DSH 环境可忽略）'))
    print('SOFFICE  = ' + (soff or 'missing（装 LibreOffice 即有通用渲染/导出通道）'))
    print('PYLIBS   = ' + (libs or '用解释器 site-packages'))
    print('PDFLIBS  = ' + (', '.join(res['pdf_libs']) or 'none（pymupdf 属核心档：render 出图、pdf/ocr/pdf2docx 都靠它——一键补: docwk.py setup）'))
    best = 'Word（版式/页码以它为准）' if res['word_com'].startswith('ok') else ('Kit' if (node and kit) else ('LibreOffice' if soff else 'none'))
    print('建议通道 = ' + best + ('' if best == 'none' else '（判版式用 render，页码用 toc-from-pdf）'))
    if best == 'none':
        print('提示：装 LibreOffice 或 Microsoft Word 任一个即可跑渲染类子命令；只读/改写内容不需要它们。')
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

        bad_n = 0
        for name, ok in checks:
            bad_n += 0 if ok else 1
            print('%-4s %s' % ('PASS' if ok else 'FAIL', name))
        print('---- SELFTEST FAIL %d' % bad_n)
        return 0 if bad_n == 0 else 1
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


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
    return cmd_pass('xlsx_check.py', argv)


def cmd_xlsx_recalc(argv):
    if len(argv) < 2:
        sys.stderr.write('用法: docwk.py xlsx-recalc IN.xlsx OUT.xlsx\n')
        return 2
    src = _need(argv[0])
    dst = os.path.abspath(argv[1])  # 缺陷A（2026-12-15 外部验收）：相对路径会被 Excel COM 按它自己的工作目录解析——入口先归一，ps1 内还有双保险
    rc, out, err = run_capture([PS_SHELL, '-NoProfile', '-File', os.path.join(HERE, 'xlsx_recalc.ps1'),
                                '-Path', src, '-Out', dst], timeout=300)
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
    cmd = [PS_SHELL, '-NoProfile', '-File', ps]
    if argv and argv[0] == '--core':
        cmd += ['-Core']
    rc, out, err = run_capture(cmd, timeout=1800)
    sys.stdout.write(out)
    sys.stderr.write(err)
    if rc != 0:
        sys.stderr.write('SETUP_FAIL rc=%s——三源皆败多为网络/代理；退路是按 requirements.txt / requirements-pdf.txt 手工 pip\n' % rc)
    return rc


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
    return cmd_pass('pptx_check.py', argv)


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
        rc2, o2, e2 = run_capture([node, kit, 'render', '--input', pdf, '--output-dir', out, '--pages', pages], timeout=300)
        sys.stdout.write(o2)
        print('CHANNEL=kit-pptx-pdf（只渲了 %s 页；PPT 版式真值优先用 PowerPoint COM 导出比对）' % pages)
        return 0 if rc2 == 0 else 3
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
        lack = [c for c in (cell.get('requires') or {}).get('caps', []) if not _cap(c)]
        if lack:
            skips.append('%s 缺能力 %s（本机没这条通道/库，见 README 依赖矩阵）' % (cell['id'], ','.join(lack)))
            continue
        ran += 1
        t0 = _t.time()
        cell_ok, why = True, ''
        for n, st in enumerate(cell['steps']):
            tmpd = os.path.join(tmp_root, cell['id'])
            shutil.rmtree(tmpd, ignore_errors=True)
            os.makedirs(tmpd, exist_ok=True)
            def expand(x):
                if isinstance(x, list):
                    return [expand(y) for y in x]
                return x.replace('{FIX}', FIX).replace('{TMP}', tmpd) if isinstance(x, str) else x
            c = st['cmd']
            if isinstance(c, str):
                cmd2 = [PY, os.path.join(HERE, 'docwk.py'), c]
            elif c[0] == 'pyliteral':   # 绕过启动器直跑某脚本（字节码卫生格：验 docwk.py 自身的禁用位）
                cmd2 = [PY, os.path.join(HERE, c[1])] + expand(list(c[2:]))
            elif c[0] == 'pwsh':
                cmd2 = [PS_SHELL, '-NoProfile', '-File', os.path.join(HERE, c[1] + '.ps1')] + expand(list(c[2:]))
            else:
                cmd2 = [PY, os.path.join(HERE, 'docwk.py')] + expand(list(c))
            step_cwd = expand(st['cwd']) if st.get('cwd') else None   # 步骤级 cwd（缺陷 A 的相对路径判据格要用）
            rc, out, err = run_capture(cmd2, cwd=step_cwd, timeout=300)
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

ROUTES = {
    'spec': cmd_spec, 'check': cmd_check, 'normalize': cmd_normalize, 'render': cmd_render,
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
    'doctor': cmd_doctor,
    'images': lambda a: cmd_pass('ref_images.py', a),
    'selftest': cmd_selftest, 'lint': cmd_lint, 'regress': cmd_regress, 'quick': cmd_quick, 'setup': cmd_setup,
}


def main(argv):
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
    if args and args[0] in ('-h', '--help'):
        print(__doc__)
        print('用法: docwk.py %s <参数…>（完整说明见顶部）' % sub)
        return 0
    return ROUTES[sub](args)


if __name__ == '__main__':
    try:
        sys.exit(main(sys.argv))
    except KeyboardInterrupt:
        sys.exit(130)
    except SystemExit:
        raise
    except Exception as e:
        sys.stderr.write('docwk 失败: %s: %s\n先用 docwk.py --help 看用法；这是脚本 bug 的话记进任务档案的未修项，别写成新的一条坑。\n'
                         % (type(e).__name__, e))
        sys.exit(2)
