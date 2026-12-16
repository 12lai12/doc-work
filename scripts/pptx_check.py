# -*- coding: utf-8 -*-
r"""pptx_check —— PPT 的断言层（默认不渲图）。

判据两类：
  结构类（python-pptx，永远可跑）：空占位符、整册手画、文字墙、字号过小、字体缺失、图片有效 DPI
  版式类（PowerPoint COM，2 秒量完一册）：文字溢出、形状越界 —— 这两条以前只能"渲成图再肉眼看"，
  现在用 TextFrame2.TextRange.BoundHeight 直接量，禁止再逐页读图。

用法：python pptx_check.py IN.pptx [--no-com] [--max-chars 350] [--min-font 12] [--min-dpi 120]
       [--app auto|PowerPoint.Application|KWPP.Application|WPP.Application]
退出码：0 无 FAIL；1 有 FAIL；2 用法/输入错。
"""
import sys, os, json, shutil, subprocess, tempfile

# 壳解析与 docwk.py/xlsx_check.py 同口径（装机实测 P1-2：这里曾硬编码 'pwsh'，
# PATH 上没有 pwsh 的机器整轮「文字溢出/形状越界」判据静默失效）。
def _ps_shell():
    s = shutil.which('pwsh') or shutil.which('powershell')
    if s:
        return s
    sr = os.environ.get('SystemRoot')
    q = os.path.join(sr, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe') if sr else None
    return q if q and os.path.exists(q) else 'pwsh'


PS_SHELL = _ps_shell()


def _kill_office_pids(pidfile):
    """按 ps1 回执精确收拾本次新增 PID。超时杀的是 powershell 本体，ps1 的 finally 来不及跑，
    只能靠这份回执收尾；只杀回执里记的号，绝不按进程名杀（WPS 同名进程里混着用户自己开的实例）。"""
    try:
        with open(pidfile, encoding='ascii', errors='ignore') as f:
            ids = [int(x) for x in f.read().replace(',', ' ').split() if x.isdigit()]
    except Exception:
        return
    for pid in ids:
        try:
            subprocess.run(['taskkill', '/PID', str(pid), '/F'], capture_output=True, timeout=15)
        except Exception:
            pass

try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)


# 中文字体名与注册表英文名对不上是常态（注册表只有 Microsoft YaHei，稿子里写的是微软雅黑）
FONT_ALIAS = {
    '微软雅黑': ['Microsoft YaHei'], '宋体': ['SimSun'], '新宋体': ['NSimSun'],
    '黑体': ['SimHei'], '楷体': ['KaiTi'], '仿宋': ['FangSong'],
    '等线': ['DengXian'], '华文仿宋': ['STFangsong'], '华文楷体': ['STKaiti'],
    '华文宋体': ['STSong'], '华文中宋': ['STZhongsong'], '华文细黑': ['STXihei'],
    '方正舒体': ['FZShuTi'], '方正姚体': ['FZYaoTi'], '幼圆': ['YouYuan'],
    '隶书': ['LiSu'], '思源黑体': ['Source Han Sans'], '思源宋体': ['Source Han Serif'],
}


def _font_known(name, installed):
    if not installed:
        return True
    if name in installed:
        return True
    for a in FONT_ALIAS.get(name, []):
        if any(a in i for i in installed):
            return True
    return any(name in i for i in installed)


def installed_fonts():
    names = set()
    try:
        import winreg
        for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                k = winreg.OpenKey(root, r'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts')
            except OSError:
                continue
            i = 0
            while True:
                try:
                    n, v, _ = winreg.EnumValue(k, i)
                except OSError:
                    break
                names.add(n.split(' (')[0].strip())
                i += 1
    except Exception:
        pass
    return names


def com_measure(path, app=None):
    """调 PowerPoint/WPS 演示 COM 量溢出/越界。拿不到就返回 (None, 原因)，绝不假装成功。

    2026-12-16 WPS 适配：-PidFile 透传 ps1 的 PID 回执（超时被杀时靠它收尾），
    -App 透传给 pptx_measure.ps1 选 COM 入口；都不传时 ps1 走 auto，老调用方行为不变。"""
    ps1 = os.path.join(HERE, 'pptx_measure.ps1')
    if not os.path.exists(ps1):
        return None, 'pptx_measure.ps1 缺失'
    tmpd = tempfile.mkdtemp(prefix='pptxms_')
    pidfile = os.path.join(tmpd, 'office.pids')
    cmd = [PS_SHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ps1, '-Path', path, '-PidFile', pidfile]
    if app:
        cmd += ['-App', app]
    try:
        p = subprocess.run(cmd, capture_output=True, timeout=180)
        txt = (p.stdout or b'').decode('utf-8', 'ignore').strip()
        # stdout 契约：只取首个以 { 开头的行——诊断（SUITE= 等）一律走 stderr（外部评测 P1-3：诊断行曾把整段
        # json.loads 挤成 Extra data，两条版式断言整行消失却只留一句 WARN）。照 xlsx_check 的收口写法。
        first = next((ln.strip() for ln in txt.splitlines() if ln.strip().startswith('{')), '')
        if p.returncode != 0 or not first:
            err_tail = (p.stderr or b'').decode('utf-8', 'ignore').strip()
            return None, 'COM 不可用（受限沙箱或未装 PowerPoint/WPS 演示）：' + (txt or err_tail)[:120]
        d = json.loads(first)
        if d.get('error'):
            return None, 'COM 报错：' + str(d['error'])[:120]
        return d, None
    except Exception as e:
        _kill_office_pids(pidfile)  # 超时/异常：ps1 的 finally 没跑到，按回执补杀
        return None, 'COM 调用失败：' + str(e)[:120]
    finally:
        shutil.rmtree(tmpd, ignore_errors=True)


def main(argv):
    if len(argv) < 2 or argv[1] in ('-h', '--help'):
        print(__doc__)
        return 0 if len(argv) > 1 else 2
    src = argv[1]
    if not os.path.exists(src):
        sys.stderr.write('找不到文件: %s\n' % src)
        return 2
    if not src.lower().endswith(('.pptx', '.potx')):
        sys.stderr.write('pptx_check 要的是 .pptx/.potx；.ppt 先用 PowerPoint 另存为 .pptx\n')
        return 2
    max_chars = int(argv[argv.index('--max-chars') + 1]) if '--max-chars' in argv else 350
    min_font = float(argv[argv.index('--min-font') + 1]) if '--min-font' in argv else 12.0
    min_dpi = int(argv[argv.index('--min-dpi') + 1]) if '--min-dpi' in argv else 120
    app = argv[argv.index('--app') + 1] if '--app' in argv else None  # 透传给 pptx_measure.ps1；缺省 None=不传，ps1 侧 auto

    from pptx_probe import spec_of
    spec = spec_of(src, detail=True)
    rows = []
    fails = warns = 0

    def add(sev, name, note=''):
        nonlocal fails, warns
        if sev == 'FAIL':
            fails += 1
        elif sev == 'WARN':
            warns += 1
        rows.append((sev, name, note))

    c = spec['counts']
    # 结构类
    add('PASS' if c['empty_placeholders'] == 0 else 'FAIL', '空占位符=0',
        '' if c['empty_placeholders'] == 0 else str(spec['empty_placeholders'][:3]))
    hand_drawn = spec['blank_ratio'] >= 0.8 and c['placeholders'] == 0
    add('WARN' if hand_drawn else 'PASS', '非整册手画',
        'Blank 版式占 %.0f%%、占位符 0 —— 全是画上去的框，后期改不动、换模板要重画' % (spec['blank_ratio'] * 100)
        if hand_drawn else '有用到版式/占位符')
    dense = [s['i'] for s in spec['slides_detail'] if s['chars'] > max_chars]
    add('WARN' if dense else 'PASS', '单页字数 ≤%d' % max_chars,
        '超密度页：' + ','.join(map(str, dense[:8])) if dense else '')
    small = []
    for s in spec['slides_detail']:
        for sh in s['shapes']:
            for sz in sh.get('sizes') or []:
                if sz < min_font:
                    small.append((s['i'], sz))
                    break
    add('WARN' if small else 'PASS', '字号 ≥%gpt' % min_font,
        '偏小页：' + ','.join('%d(%gpt)' % x for x in small[:6]) if small else '')
    inst = installed_fonts()
    missing = [f for f in spec['fonts'] if not _font_known(f, inst)]
    add('WARN' if missing else 'PASS', '字体本机都有',
        '缺：' + ','.join(missing[:6]) + '（会按替代字体排，行高会变）' if missing else '')
    lowdpi = []
    for s in spec['slides_detail']:
        for sh in s['shapes']:
            im = sh.get('image')
            if im and im.get('dpi') and im['dpi'] < min_dpi:
                lowdpi.append((s['i'], im['dpi']))
    add('WARN' if lowdpi else 'PASS', '图片有效 DPI ≥%d' % min_dpi,
        '低清：' + ','.join('p%d(%ddpi)' % x for x in lowdpi[:6]) if lowdpi else '')

    # 版式类（COM）
    if '--no-com' in argv:
        add('NOTE', 'COM 量测', '按 --no-com 跳过；溢出/越界这两条这次没验')
    else:
        m, err = com_measure(src, app)
        if m is None:
            add('WARN', 'COM 量测', (err or '不可用') + '——「文字溢出/形状越界」两条本次未验，别当通过')
        else:
            add('PASS' if not m['overflow'] else 'FAIL', '文字溢出=0',
                '' if not m['overflow'] else '; '.join('p%d %s h=%s<bound %s' %
                    (o['slide'], o['name'][:12], o['h'], o['boundH']) for o in m['overflow'][:5]))
            add('PASS' if not m['offslide'] else 'FAIL', '形状越界=0',
                '' if not m['offslide'] else '; '.join('p%d %s 右%.0f/下%.0f' %
                    (o['slide'], o['name'][:12], o['right'], o['bottom']) for o in m['offslide'][:5]))
            add('NOTE', '量测规模', '%d 页 / %d 形状，画布 %.0fx%.0f pt' % (m['slides'], m['shapes'], m['slideW'], m['slideH']))

    print('== %s | %d 页 %.2fx%.2fin | 版式 %d 种，用了 %s' % (
        os.path.basename(src), spec['slides'], spec['size']['w_in'], spec['size']['h_in'],
        len(spec['layouts']), json.dumps(spec['layout_usage'], ensure_ascii=False)))
    for sev, name, note in rows:
        print('%-4s %-22s %s' % (sev, name, note))
    print('---- FAIL %d / WARN %d' % (fails, warns))
    return 0 if fails == 0 else 1


if __name__ == '__main__':
    sys.exit(main(sys.argv))