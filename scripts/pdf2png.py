#!/usr/bin/env python
# -*- coding: utf-8 -*-
r"""PDF → 整页 PNG（PyMuPDF 光栅化）。渲染类的铁律在这里落一次：图数必须等于要的页数。

用法: python pdf2png.py IN.pdf --out 目录 [--pages 1,2] [--dpi 150]
     （--pages all 或省略＝整册；越界页号打 OUT_OF_RANGE=… 并以退 3 收）
退出码: 0 图数齐 / 2 用法或输入错 / 3 图数不足或越页 / 4 缺 PyMuPDF

为什么单独一个文件：Word COM 只能导出 PDF，PDF→PNG 还得有人干。Kit 不在（非 DSH 环境）时，
word_pagepng.ps1 就以 -PyExe 调这里，避免「Word 可用却一张图都出不来」。
"""
import argparse, os, sys


def _add_libs():
    r"""库目录：DOC_WORK_LIBS → 同级 libs/ → 逐级向上找宿主常驻库目录（探不到就走 site-packages）。"""
    v = os.environ.get('DOC_WORK_LIBS')
    if v:
        for p in v.split(os.pathsep):
            if p.strip() and os.path.isdir(p.strip()):
                sys.path.insert(0, p.strip())
                return p.strip()
    d = os.path.dirname(os.path.abspath(__file__))
    for _ in range(7):
        for cand in (os.path.join(d, 'libs'), os.path.join(d, chr(24037) + chr(20855), 'doc-pylibs')):
            if os.path.isdir(cand):
                sys.path.insert(0, cand)
                return cand
        nd = os.path.dirname(d)
        if nd == d:
            break
        d = nd
    return None


def raster(pdf, outdir, pages='all', dpi=150):
    """返回 0 图数齐／3 不足或越页／4 缺库／2 输入错。pages 支持 '1,2' 与 'all'。"""
    _add_libs()
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf
        except ImportError:
            sys.stderr.write("缺 pymupdf：pip install pymupdf（或把已含该库的目录指到 DOC_WORK_LIBS）\n")
            return 4
    if not os.path.exists(pdf):
        sys.stderr.write('找不到 PDF: %s\n' % pdf)
        return 2
    want = None if str(pages).lower() == 'all' else [int(x) for x in str(pages).split(',') if x.strip().isdigit()]
    os.makedirs(outdir, exist_ok=True)
    doc = pymupdf.open(pdf)
    try:
        n = doc.page_count
        idx = want if want else list(range(1, n + 1))
        made, oob = 0, []
        for pno in idx:
            if pno < 1 or pno > n:
                oob.append(pno)
                continue
            doc[pno - 1].get_pixmap(dpi=int(dpi)).save(os.path.join(outdir, 'page-%02d.png' % pno))
            made += 1
    finally:
        doc.close()
    if oob:
        print('OUT_OF_RANGE=' + ','.join(str(x) for x in oob) + '（文档共 %d 页）' % n)
    print('PNG=%d/%d -> %s' % (made, len(idx), outdir))
    if made and made == len(idx) and not oob:
        print('PASS 页图齐')
        return 0
    print('FAIL 图数不足或越页（made=%d want=%d oob=%s）——别当成渲染成功' % (made, len(idx), oob))
    return 3


def main(argv):
    ap = argparse.ArgumentParser(description='PDF → 整页 PNG（断言图数＝页数）')
    ap.add_argument('pdf')
    ap.add_argument('--out', required=True)
    ap.add_argument('--pages', default='all')
    ap.add_argument('--dpi', type=int, default=150)
    a = ap.parse_args(argv[1:])
    return raster(a.pdf, a.out, a.pages, a.dpi)


if __name__ == '__main__':
    sys.exit(main(sys.argv))
