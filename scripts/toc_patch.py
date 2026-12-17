# -*- coding: utf-8 -*-
"""把目录里的 __PG__ 换成实测页码。用法: toc_patch.py <in.docx> <pages.json> <out.docx>"""
import sys, json
sys.stdout.reconfigure(encoding='utf-8')
from docx import Document

def norm(title):
    t = title.strip()
    if t.startswith('内容提要'):
        return '内容提要'
    if t.startswith('关键词'):
        return '关键词'
    return t

def main():
    argv = sys.argv[1:]
    USAGE = "usage: python toc_patch.py IN.docx pages.json OUT.docx" + chr(10)
    SHAPE = 'pages.json 形态: [{"title": str, "level": int, "page": int}, ...]（level==0 的条目提供页码；由 word_measure.ps1 实测整理）' + chr(10)
    if '-h' in argv or '--help' in argv:
        sys.stdout.write(__doc__ + chr(10) + SHAPE)
        sys.exit(0)
    if len(argv) < 3:
        sys.stderr.write(USAGE + SHAPE)
        sys.exit(2)
    src, pgfile, dst = argv[0], argv[1], argv[2]
    try:
        pages = json.load(open(pgfile, encoding='utf-8'))
    except Exception as e:
        sys.stderr.write("pages.json 读不动: %s: %s" % (type(e).__name__, e) + chr(10))
        sys.stderr.write(USAGE + SHAPE)
        sys.exit(2)
    # 实测：传成 {"a":"b"} 时 item['level'] 抛 TypeError traceback，判据全靠猜
    if not isinstance(pages, list) or any(not isinstance(x, dict) or 'level' not in x or 'page' not in x or 'title' not in x for x in pages):
        sys.stderr.write("pages.json 形态不对，首项实得: %r" % (pages[0] if isinstance(pages, list) and pages else pages) + chr(10))
        sys.stderr.write(USAGE + SHAPE)
        sys.exit(2)
    lvl0 = {}
    for item in pages:
        if item['level'] == 0 and item['page']:
            lvl0.setdefault(norm(item['title']), item['page'])
    doc = Document(src)
    filled, missing = [], []
    for p in doc.paragraphs:
        if '__PG__' not in p.text:
            continue
        name = None
        for r in p.runs:
            if '__PG__' in r.text:
                pass
            elif r.text.strip() and name is None:
                name = r.text.strip()
        if name is None or name not in lvl0:
            missing.append(name)
            continue
        pg = str(lvl0[name])
        for r in p.runs:
            if '__PG__' in r.text:
                r.text = r.text.replace('__PG__', pg)
        filled.append((name, pg))
    print('filled', len(filled), 'missing', len(missing), missing)
    for n, g in filled:
        print('  ', n, '->', g)
    # 第 10 份外部评测 F4：曾出现 filled 0 missing 2 仍退 0 落盘——成品带着 __PG__ 静默出厂。
    # 全 miss 几乎必是形态问题：标题与 __PG__ 挤在同一 run（取标题逻辑跳过含 __PG__ 的 run）
    # 或 pages.json 的 level==0 标题对不上。此时不写文件，退 1 给出路。
    if not filled and missing:
        sys.stderr.write("FAIL __PG__ 全部未命中（filled 0 / missing %d）：未写文件。"
                         "检查 run 拆分——① 目录段里标题与 __PG__ 若同一 run，取不到标题（两遍法产物应拆开）；"
                         "② pages.json 中 level==0 的 title 与段内 run 文本是否逐字对得上。" % len(missing) + chr(10))
        sys.exit(1)
    if not filled and not missing:
        print('WARN 全文没找到含 __PG__ 的段落：确认输入是待回填的目录草稿（两遍法第一遍产物），否则本次 0 改动不算回填成功')
    doc.save(dst)

if __name__ == '__main__':
    main()
