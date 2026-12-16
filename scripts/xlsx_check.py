# -*- coding: utf-8 -*-
r"""xlsx_check —— Excel 的断言层（默认不渲图）。

四条硬判据（FAIL）：
  错误值（#REF!/#DIV/0! 等）／公式无缓存（别人打开看到空白）／缓存过期（重算后数值变了）／工作表读不出
WARN：文本溢出列宽（显示被截断）、合并单元格过多、usedRange 虚胖（大段空行空列）
NOTE：数字存成文本（学号/编号属正常）、图表/图片数

用法：python xlsx_check.py IN.xlsx [--no-com] [--tol 1e-9] [--app auto|Excel.Application|KET.Application|ET.Application]
退出码：0 无 FAIL；1 有 FAIL；2 用法/输入错
"""
import sys, os, json, subprocess, tempfile, shutil

ERR_TOKENS = ('#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NULL!', '#NUM!', '#SPILL!', '#CALC!')

try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
# 与 docwk.py 同口径：PATH 全空时退 SystemRoot 固定路径（名册用剥 PATH 的合成环境守这条）
def _ps_shell():
    s = shutil.which('pwsh') or shutil.which('powershell')
    if s:
        return s
    sr = os.environ.get('SystemRoot')
    q = os.path.join(sr, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe') if sr else None
    return q if q and os.path.exists(q) else 'pwsh'


PS_SHELL = _ps_shell()  # 只有 5.1 的机器别因缺 pwsh 让缓存时效恒 WARN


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



def recalc_copy(path, app=None):
    """让 Excel 真算一遍并存副本；拿不到就返回 (None, 原因)。

    2026-12-16 WPS 适配：-PidFile 透传 ps1 的 PID 回执（超时被杀时靠它收尾），
    -App 透传给 xlsx_recalc.ps1 选 COM 入口；都不传时 ps1 走 auto，老调用方行为不变。"""
    ps1 = os.path.join(HERE, 'xlsx_recalc.ps1')
    if not os.path.exists(ps1):
        return None, '缺 xlsx_recalc.ps1'
    tmpd = tempfile.mkdtemp(prefix='xlsxrc_')
    out = os.path.join(tmpd, 'recalc.xlsx')
    pidfile = os.path.join(tmpd, 'office.pids')
    cmd = [PS_SHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ps1, '-Path', path, '-Out', out, '-PidFile', pidfile]
    if app:
        cmd += ['-App', app]
    try:
        p = subprocess.run(cmd, capture_output=True, timeout=300)
        txt = (p.stdout or b'').decode('utf-8', 'ignore').strip()
        # stdout 契约：只取首个以 { 开头的行——诊断信息（SUITE=/GHOST_CLEAN 等）一律走 stderr（缺陷 B，v0.1.4 双侧都收口）
        first = next((ln.strip() for ln in txt.splitlines() if ln.strip().startswith('{')), '')
        if p.returncode != 0 or not first:
            shutil.rmtree(tmpd, ignore_errors=True)
            return None, 'COM 不可用或重算失败：' + txt[:120]
        d = json.loads(first)
        if d.get('error'):
            shutil.rmtree(tmpd, ignore_errors=True)
            return None, 'Excel 重算报错：' + str(d['error'])[:120]
        if not os.path.exists(out):
            shutil.rmtree(tmpd, ignore_errors=True)
            return None, '重算报 ok 但产物不在盘上（ps1 侧已断言，此处理应到不了）'
        return out, None
    except Exception as e:
        _kill_office_pids(pidfile)  # 超时/异常：ps1 的 finally 没跑到，按回执补杀
        shutil.rmtree(tmpd, ignore_errors=True)
        return None, '调用失败：' + str(e)[:120]


def diff_cached(old_path, new_path, tol):
    """对比原缓存值 vs 重算值，返回变动的单元格（含公式的才算）。"""
    import openpyxl
    wbf = openpyxl.load_workbook(old_path, data_only=False)
    vo = openpyxl.load_workbook(old_path, data_only=True)
    vn = openpyxl.load_workbook(new_path, data_only=True)
    changed, volatile, new_errors = [], 0, []
    VOLATILE = ('NOW(', 'TODAY(', 'RAND(', 'RANDBETWEEN(', 'OFFSET(', 'INDIRECT(')
    for ws in wbf.worksheets:
        if ws.title not in vn.sheetnames:
            continue
        for row in ws.iter_rows():
            for c in row:
                if not (isinstance(c.value, str) and c.value.startswith('=')):
                    continue
                if any(v in c.value.upper() for v in VOLATILE):
                    volatile += 1
                a = vo[ws.title][c.coordinate].value
                b = vn[ws.title][c.coordinate].value
                if isinstance(a, (int, float)) and isinstance(b, (int, float)):
                    if abs(float(a) - float(b)) > tol:
                        changed.append('%s!%s %s→%s' % (ws.title, c.coordinate, a, b))
                elif a != b:
                    changed.append('%s!%s %r→%r' % (ws.title, c.coordinate, a, b))
                nb = vn[ws.title][c.coordinate].value
                if isinstance(nb, str) and nb.strip() in ERR_TOKENS:
                    new_errors.append('%s!%s=%s' % (ws.title, c.coordinate, nb.strip()))
    return changed, volatile, new_errors


def main(argv):
    if len(argv) < 2 or argv[1] in ('-h', '--help'):
        print(__doc__)
        return 0 if len(argv) > 1 else 2
    src = argv[1]
    if not os.path.exists(src):
        sys.stderr.write('找不到文件: %s\n' % src)
        return 2
    if not src.lower().endswith(('.xlsx', '.xlsm')):
        sys.stderr.write('xlsx_check 要的是 .xlsx/.xlsm（.xls 先另存为 .xlsx）\n')
        return 2
    tol = float(argv[argv.index('--tol') + 1]) if '--tol' in argv else 1e-9
    app = argv[argv.index('--app') + 1] if '--app' in argv else None  # 透传给 xlsx_recalc.ps1；缺省 None=不传，ps1 侧 auto

    from xlsx_probe import spec_of
    spec = spec_of(src, detail=True)
    rows, fails, warns = [], 0, 0

    def add(sev, name, note=''):
        nonlocal fails, warns
        if sev == 'FAIL':
            fails += 1
        elif sev == 'WARN':
            warns += 1
        rows.append((sev, name, note))

    add('PASS' if not spec['errors'] else 'FAIL', '错误值=0', '; '.join(spec['errors'][:5]))
    add('PASS' if not spec['uncached'] else 'FAIL', '公式都有缓存值=1',
        '' if not spec['uncached'] else '这些格没人算过（别人打开是空白）：' + ', '.join(spec['uncached'][:6]) + '；跑 docwk.py xlsx-recalc 修')

    # 文本溢出列宽：只在"右侧有内容"时才算真截断
    import openpyxl
    wb = openpyxl.load_workbook(src)
    clipped = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if not isinstance(c.value, str) or len(c.value) < 4:
                    continue
                w = (ws.column_dimensions.get(c.column_letter).width if c.column_letter in ws.column_dimensions else None) or 8.43
                need = sum(2 if ord(ch) > 127 else 1 for ch in c.value)
                right = ws.cell(row=c.row, column=c.column + 1).value
                if need > w * 1.5 and right not in (None, ''):
                    clipped.append('%s!%s(%d>%.0f)' % (ws.title, c.coordinate, need, w))
    add('WARN' if clipped else 'PASS', '文本未被列宽截断', '; '.join(clipped[:5]))

    fat = []
    for ws in wb.worksheets:
        if not ws.max_row or not ws.max_column:
            continue
        last_row = max((c.row for r in ws.iter_rows() for c in r if c.value is not None), default=0)
        last_col = max((c.column for r in ws.iter_rows() for c in r if c.value is not None), default=0)
        if ws.max_row - last_row > 50 or ws.max_column - last_col > 20:
            fat.append('%s(%d行/%d列 空转)' % (ws.title, ws.max_row - last_row, ws.max_column - last_col))
    add('WARN' if fat else 'PASS', 'usedRange 不虚胖', '; '.join(fat[:4]))

    # 打印宽度：列宽合计（字符单位）vs 可打印宽度（字符单位，按纸张/方向估）
    wide = []
    for ws in wb.worksheets:
        used = [c for c in wb[ws.title].column_dimensions] or []
        total = 0.0
        for i in range(1, (ws.max_column or 1) + 1):
            from openpyxl.utils import get_column_letter
            w = ws.column_dimensions.get(get_column_letter(i))
            total += (w.width if w and w.width else 8.43)
        land = str(ws.page_setup.orientation or '').lower().startswith('landscape')
        paper = ws.page_setup.paperSize or 9      # 9 = A4
        base = 11.69 if paper == 9 else 11.0
        if land:
            cap_chars = (base - 1.4) / 0.073
        else:
            cap_chars = ((8.27 if paper == 9 else 8.5) - 1.4) / 0.073
        if total > cap_chars * 1.02:
            wide.append('%s(%.0f字符>%.0f, %s)' % (ws.title, total, cap_chars, '横向' if land else '纵向'))
    add('WARN' if wide else 'PASS', '打印宽度不超页', '; '.join(wide[:3]))

    ratio = (spec['merged'] / spec['cells']) if spec['cells'] else 0
    add('WARN' if ratio > 0.2 else 'PASS', '合并单元格 ≤20%', '合并 %d / 非空 %d = %.0f%%' % (spec['merged'], spec['cells'], ratio * 100))
    add('NOTE', '数字存成文本', '%d 处（学号/编号属正常，别当错）' % spec['numeric_text'] if spec['numeric_text'] else '0')
    add('NOTE', '图表/图片', '%d 图 / %d 片' % (spec['charts'], spec['images']))

    # 缓存过期（COM 重算对比）
    if '--no-com' in argv:
        add('NOTE', '缓存时效', '按 --no-com 跳过：没验"重算后数值是否变化"')
    elif spec['formulas'] == 0:
        add('NOTE', '缓存时效', '这本没有公式，跳过重算')
    else:
        tmp, err = recalc_copy(src, app)
        if tmp is None:
            add('WARN', '缓存时效', err or '不可用')
        else:
            try:
                changed, volatile, new_errors = diff_cached(src, tmp, tol)
            finally:
                shutil.rmtree(os.path.dirname(tmp), ignore_errors=True)
            if new_errors:
                add('FAIL', '重算后错误值=0', 'Excel 真算出来是错的：' + '; '.join(new_errors[:5]))
            else:
                add('PASS', '重算后错误值=0')
            if not changed:
                add('PASS', '缓存与重算一致', '%d 个公式全部核对' % spec['formulas'] if not volatile else '（含 %d 个易变函数，仍一致）' % volatile)
            elif volatile:
                add('NOTE', '缓存与重算有差', '%d 处变动，但含 %d 个易变函数（NOW/RAND 等），属正常：%s' % (len(changed), volatile, '; '.join(changed[:3])))
            else:
                add('FAIL', '缓存与重算一致', '%d 处旧值：%s' % (len(changed), '; '.join(changed[:5])))

    print('== %s | %d 表 | 非空 %d 格 | 公式 %d | 图 %d/片 %d' % (
        os.path.basename(src), len(spec['sheets']), spec['cells'], spec['formulas'], spec['charts'], spec['images']))
    for sev, name, note in rows:
        print('%-4s %-20s %s' % (sev, name, note))
    print('---- FAIL %d / WARN %d' % (fails, warns))
    return 0 if fails == 0 else 1


if __name__ == '__main__':
    sys.exit(main(sys.argv))