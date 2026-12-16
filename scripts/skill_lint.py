# -*- coding: utf-8 -*-
r"""doc-work 技能自身的守门：把「这个 skill 该怎么长」变成机器断言。

判据（任何一条 FAIL 即退出 1）：
  1. 交叉引用：SKILL.md 里提到的 references/ 、templates/ 、scripts/ 实体必须存在
  2. 无个案数值：SKILL.md 不许出现某份稿子的体积/页数/坐标（个案进宿主自己的任务档案）
  3. 坑条格式：pitfalls.md 每条必须含 触发面/假绿长相/探针/处置 四字段（缺一即红）
  4. 脚本自证：scripts/ 下每个脚本都要有「打印计数」+「非零退出」两条路径
  5. 索引齐全：每个脚本都要在 SKILL.md 脚本索引里登记
  6. 结构件：SKILL.md 必备小节齐（缺失即红）
  7. 发布卫生：全仓不许出现某台机器的痕迹（用户目录、盘符路径、宿主专有目录、真实姓名）
  8. 依赖耦合：脚本 import 的第三方模块名，requirements.txt 里必须有能装上它的包名（照清单装完名册不该红）
  9. 外壳编码：含非 ASCII 的 .ps1 必须带 UTF-8 BOM，否则 Windows 自带的 PowerShell 5.1 直接解析报错
  10. 字节码卫生：技能树内不得残留 __pycache__/ 或 .pyc——12-15 外部验收实测任何脚本 import 即在装出的副本里长 .pyc，安装统计与孤儿清理全失真
  WARN（不影响退出码）：行数预算 SKILL.md<=140、pitfalls<=130（90→130 见判据里 2026-12-16 的注释）
  自用副本跑判据加 --private：跳过 7（发布卫生）、把 2b（项目个案词）降为 WARN——通用性约束只对发布出去的那份有意义

用法：python skill_lint.py [--skill <doc-work 目录>] [--scripts <脚本目录>]
"""
import os, re, sys, glob

NL = chr(10)
HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_SKILL = os.path.dirname(HERE)   # 仓库根＝skill 根
DEFAULT_SCRIPTS = HERE

NEED_SECTIONS = ['## 0. 边界', '## 1. 开工 30 秒', '## 2. 骨架', '## 3. 自证契约',
                 '## 4. 准入判据', '## 5. 格式路由', '## 6. 铁律', '## 7. 按需加载', '## 8. 脚本索引']
CASE_NUM_PATTERNS = [
    (r'\d+(?:\.\d+)?\s*MB', '体积数字'),
    (r'x0\s*=\s*\d+', '渲图坐标'),
    (r'\b\d{2,}/\d{2,}\b', '比分式计数（如 26/26）'),
    (r'\b\d{2,}\s*页', '具体页数'),
    (r'\b\d+\.\d+\s*页', '小数页数'),
]
FIELDS = ['触发面', '假绿长相', '探针', '处置']
# 技能正文不许出现具体项目/个人的痕迹：技能是通用的，个案属于宿主自己的档案
CASE_WORDS = ['毕业设计', '毕设', '开题报告', '三方协议', '成绩鉴定表']

# 发布卫生（7）：某台机器的路径或身份泄漏进仓库，等于把环境写死，别人 clone 下来跑不通。
# 词面一律拆开拼（chr 拼接），否则这段声明本身会被自己的规则判红。
BS = chr(92)          # 反斜杠
SL = chr(47)          # 正斜杠
PRIVACY_WORDS = [
    '1803' + '8',
    'C:' + BS + 'Users' + BS,
    'D:' + BS + 'DeepSeek',
    ''.join(['来', '浩', '然']),
]
COUPLING_PATTERNS = [
    (r'\b[A-Za-z]:' + '[' + BS + SL + ']?' + 'Users', '盘符下的用户目录'),
    ('_d' + 'sh' + '[' + BS + SL + ']', '宿主专有目录（下划线开头的那个工作区目录）'),
    ('相册' + '[' + BS + SL + ']', '宿主专有目录（图片目录）'),
]
# 耦合规则只管文档与配置：脚本里保留「按序向上探测宿主常驻库目录」的兼容分支是刻意的——
# 探不到就退回解释器自身的 site-packages，属于可移植设计而不是写死环境。
COUPLING_EXTS = ('.md', '.json', '.txt', '.yml', '.yaml', '.toml')

def main(argv):
    skill = DEFAULT_SKILL
    scripts = DEFAULT_SCRIPTS
    if '--skill' in argv:
        skill = argv[argv.index('--skill') + 1]
    if '--scripts' in argv:
        scripts = argv[argv.index('--scripts') + 1]
    private = '--private' in argv   # 自用副本允许带本机路径，跳过发布卫生(7)，其余判据照旧
    fails = []
    warns = []

    sk = open(os.path.join(skill, 'SKILL.md'), encoding='utf-8').read()
    pit = open(os.path.join(skill, 'references', 'pitfalls.md'), encoding='utf-8').read()

    # 1 交叉引用
    refs = set(re.findall(r'references/[\w./-]+\.md', sk))
    refs |= set('references/' + m for m in re.findall(r'references\\\\([\w./\\\\-]+\.md)', sk))
    tmpl = set(re.findall(r'templates/[\w._-]+', sk))
    checked = 0
    for r in sorted(refs):
        path = os.path.join(skill, r.replace('/', os.sep))
        checked += 1
        if not os.path.exists(path):
            fails.append('交叉引用断了: ' + r)
    for t in sorted(tmpl):
        path = os.path.join(skill, t.replace('/', os.sep))
        checked += 1
        if not os.path.exists(path):
            fails.append('模板引用断了: ' + t)

    # 2 个案数值（只查 SKILL.md：正文是路由，不该记样例数字）
    for pat, name in CASE_NUM_PATTERNS:
        for m in re.finditer(pat, sk):
            line = sk[:m.start()].count(NL) + 1
            ctx = sk.split(NL)[line - 1].strip()[:60]
            fails.append('SKILL.md 出现个案数值(%s) 第%d行: %s' % (name, line, ctx))

    # 7 发布卫生：全仓文本文件扫机器痕迹（路径/身份/宿主专有目录）
    hygiene = 0
    if private:
        print('NOTE 已按 --private 跳过判据 7（发布卫生）——自用副本天然带本机路径，这条只对发布副本有意义')
    for pat_root in ((skill, scripts) if not private else ()): 
        for root, dirs, fnames in os.walk(pat_root):
            dirs[:] = [d for d in dirs if d not in ('_tmp', '__pycache__', '.git', 'fixtures')]
            for fn in fnames:
                if not fn.endswith(('.md', '.py', '.ps1', '.json', '.txt', '.yml', '.toml')):
                    continue
                fp = os.path.join(root, fn)
                try:
                    body = open(fp, encoding='utf-8').read()
                except Exception:
                    continue
                hygiene += 1
                rel = os.path.relpath(fp, skill)
                if rel.startswith('..' ):
                    rel = os.path.relpath(fp, os.path.dirname(skill))
                for w in PRIVACY_WORDS:
                    if w in body:
                        fails.append('%s 泄漏本机痕迹「%s」' % (rel, w))
                for rx, nm in COUPLING_PATTERNS:
                    if not fn.endswith(COUPLING_EXTS):
                        break
                    if re.search(rx, body):
                        fails.append('%s 含%s（写死了别人的环境）' % (rel, nm))

    # 3 坑条四字段
    entries = re.findall(r'^## (\d+)\. (.+)$', pit, re.M)
    blocks = re.split(r'^## \d+\. ', pit, flags=re.M)[1:]
    for (num, title), blk in zip(entries, blocks):
        lack = [f for f in FIELDS if f not in blk]
        if lack:
            fails.append('pitfalls 第%s条「%s」缺字段: %s' % (num, title[:18], ','.join(lack)))

    # 2b 项目个案词：技能正文里出现具体项目名/人名，一律判红（它们属于 文档\<主题>范本\档案\）
    for fname in ['SKILL.md'] + ['references/' + n for n in os.listdir(os.path.join(skill, 'references')) if n.endswith('.md')]:
        p2 = os.path.join(skill, fname.replace('/', os.sep))
        if not os.path.exists(p2):
            continue
        body = open(p2, encoding='utf-8').read()
        for w in CASE_WORDS:
            if w in body:
                tgt = fails if not private else warns
                tgt.append('%s 出现项目个案词「%s」——技能要通用，个案进档案' % (fname, w))

    # 3b 探针必须真能跑（含 docwk.py 或具体脚本名），否则等于没有探针
    probe_lines = [l for l in pit.split(NL) if l.strip().startswith('- 探针：')]
    for pl in probe_lines:
        if not re.search(r'docwk\.py|\w+\.(py|ps1)', pl):
            fails.append('探针不可执行（没写命令）: ' + pl.strip()[:50])

    # 3c 语法自检：改脚本最容易留下半截文件，编译不过就根本跑不起来。
    # 用内存编译而非 py_compile.compile()——后者无视 PYTHONDONTWRITEBYTECODE/sys.dont_write_bytecode，
    # 会在 scripts/__pycache__ 落一整套 .pyc（12-15 外部验收问题3 的现场即本判据自造，22 个）。
    n_compile = 0
    for f in glob.glob(os.path.join(scripts, '*.py')):
        try:
            compile(open(f, encoding='utf-8').read(), f, 'exec')
            n_compile += 1
        except Exception as e:
            fails.append('脚本编译不过 %s: %s' % (os.path.basename(f), str(e).splitlines()[0][:60]))

    # 4 脚本自证契约
    script_files = sorted(glob.glob(os.path.join(scripts, '*.py')) + glob.glob(os.path.join(scripts, '*.ps1')))
    n_scripts = 0
    for f in script_files:
        base = os.path.basename(f)
        # 库类文件不参与「计数输出／失败退出」判据：它们被点引用（dot-source / import），
        # 既不该往 stdout 印契约行，更不该 exit——那点退出会顺手杀掉调用方脚本。
        # 判据 5（索引登记）照旧管它们：库也必须在 SKILL.md 里看得见。
        if base in ('docx_helpers.py', 'skill_lint.py', 'office_suite.ps1'):
            continue
        src = open(f, encoding='utf-8', errors='ignore').read()
        n_scripts += 1
        prints = re.search(r'(print\(|Write-Output)', src)
        exits = re.search(r'(sys\.exit\(\s*(?!0\s*\))|exit\s+[1-9]\d*)', src)
        if not prints:
            fails.append('脚本无计数输出: ' + base)
        if not exits:
            fails.append('脚本无失败退出路径: ' + base)

    # 5 索引齐全
    indexed = 0
    for f in script_files:
        base = os.path.basename(f)
        if base in ('docx_helpers.py', 'skill_lint.py'):   # 与 n_scripts 同口径（装机实测 P3：曾差 1，索引比实到多）
            continue
        indexed += 1
        if base not in sk:
            fails.append('脚本未在 SKILL.md 索引登记: ' + base)

    # 5b docwk 子命令必须登记（总入口与索引不许漂）
    dw = os.path.join(scripts, 'docwk.py')
    if os.path.exists(dw):
        src = open(dw, encoding='utf-8', errors='ignore').read()
        subs = re.findall(r"^\s{4}'([a-z-]+)':", src, re.M)
        for s in sorted(set(subs)):
            if s not in sk:
                fails.append('docwk 子命令未在 SKILL.md 登记: ' + s)

    # 6 结构件
    for sec in NEED_SECTIONS:
        if sec not in sk:
            fails.append('SKILL.md 缺小节: ' + sec)

    # 8 依赖耦合：别人照 requirements 装完，脚本必须 import 得到。历史上 rapidocr 两名混写把名册 ocr 格判红过（12-14 部署实测）。
    # v0.1.4 起依赖分两档（requirements.txt 核心 / requirements-pdf.txt 扩展），耦合判据看两档并集
    declared = set()
    for reqp in ('requirements.txt', 'requirements-pdf.txt'):
        rp = os.path.join(skill, reqp)
        if os.path.exists(rp):
            declared |= set(re.findall(r'^([A-Za-z0-9_.\-]+)', open(rp, encoding='utf-8').read(), re.M))
    ALIAS = {
        'docx': 'python-docx', 'pptx': 'python-pptx', 'openpyxl': 'openpyxl',
        'lxml': 'lxml', 'PIL': 'Pillow', 'fitz': 'pymupdf', 'pymupdf': 'pymupdf',
        'pypdf': 'pypdf', 'pdf2docx': 'pdf2docx', 'pdfplumber': 'pdfplumber',
        'reportlab': 'reportlab', 'docxtpl': 'docxtpl', 'rapidocr': 'rapidocr',
    }
    # 兼容分支（旧包名）不要求它自己的包名，但主名必须能装上——旧名+新 import 正是 v0.1.0 那个坑的长相
    FALLBACK = {'rapidocr_onnxruntime'}
    deps = set()
    extra = glob.glob(os.path.join(os.path.dirname(scripts.rstrip(os.sep)), 'tools', '*.py'))
    for f in list(script_files) + extra:
        src = open(f, encoding='utf-8', errors='ignore').read()
        for m in re.finditer(r'^[ \t]*(?:from|import)[ \t]+([A-Za-z_][A-Za-z0-9_]*)', src, re.M):
            mod = m.group(1)
            if mod in FALLBACK:
                continue
            if mod not in ALIAS:
                continue
            deps.add(mod)
            if ALIAS[mod] not in declared:
                fails.append('依赖耦合: %s import %s，requirements.txt 未声明 %s（照清单装完这格必红）'
                             % (os.path.basename(f), mod, ALIAS[mod]))

    # 9 外壳编码：.ps1 含中文又缺 BOM，powershell 5.1 按 GBK 解码→解析报错（12-14 实测 6 处），只有 pwsh7 侥幸能读
    ps1 = bom = 0
    for f in glob.glob(os.path.join(scripts, '*.ps1')):
        raw = open(f, 'rb').read()
        ps1 += 1
        has_bom = raw.startswith(b'\xef\xbb\xbf')
        bom += 1 if has_bom else 0
        if has_bom or not re.search(r'[^\x00-\x7f]', raw.decode('utf-8', 'replace')):
            continue
        fails.append('外壳编码: %s 含非 ASCII 但缺 UTF-8 BOM（powershell 5.1 会解析崩，pwsh 才正常）' % os.path.basename(f))

    # 10 字节码卫生：装出去的副本必须干净——判据 7 的 os.walk 刻意跳过 __pycache__（不扫其内容），
    # 但残留本身即污染安装统计与孤儿清理，这里单独点名计数（--private 照查：本地副本同样不许带）。
    pyc = 0
    for root in { skill, scripts }:
        for dp, dn, fns in os.walk(root):
            found = '__pycache__' in dn or any(x.endswith('.pyc') for x in fns)
            dn[:] = [d for d in dn if d not in ('_tmp', '.git', 'fixtures', 'tools', '.github', '__pycache__')]
            if found:
                pyc += 1
    if pyc:
        fails.append('字节码卫生: 树内残留 %d 处 __pycache__/.pyc——删除并确认解释器带 PYTHONDONTWRITEBYTECODE（docwk.ps1/docwk.py 已置）' % pyc)

    # WARN 行数预算
    n_sk = sk.count(NL) + 1
    n_pit = pit.count(NL) + 1
    if n_sk > 140:
        warns.append('SKILL.md 已 %d 行（预算 140）——先想清楚该删/该进代码，别直接加' % n_sk)
    # 预算 90→130（2026-12-16 WPS 适配）：这轮新增 6 条坑（pitfalls §12-§17）每条都有实测日期、
    # 可跑探针与处置，全过准入判据，不是随手记——压行会把「Name 仿冒」「按名误杀常驻实例」这类
    # 要命的事实压掉。涨预算必须在这里留话，不许悄悄放宽。
    if n_pit > 130:
        warns.append('pitfalls.md 已 %d 行（预算 130）——新坑先过准入判据' % n_pit)

    print('SCANNED refs=%d templates=%d pitfall_entries=%d scripts=%d indexed=%d' %
          (len(refs), len(tmpl), len(entries), n_scripts, indexed))
    print('COUPLED deps=%d 已声明=%d ps1=%d 带BOM=%d pyc=%d 内存编译=%d' % (len(deps), len([d for d in deps]), ps1, bom, pyc, n_compile))
    print('SIZE SKILL=%d行 pitfalls=%d行' % (n_sk, n_pit))
    for w in warns:
        print('WARN ' + w)
    for x in fails:
        print('FAIL ' + x)
    print('FAIL 合计 %d / WARN %d' % (len(fails), len(warns)))
    return 1 if fails else 0


if __name__ == '__main__':
    sys.exit(main(sys.argv))
