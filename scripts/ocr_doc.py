#!/usr/bin/env python
# -*- coding: utf-8 -*-
r"""扫描件 OCR：逐页渲染→rapidocr 识别→pXX.txt＋汇总。中文打印体实测可读出（名册 ocr 格有金标判据）。

用法: python ocr_doc.py IN.pdf -o 输出目录 [--dpi 200] [--pages 1,2]
口径：文本级抽取（读内容/检索/关键词对账）；**不保证**版面重建、手写、印章——行序是引擎检出序，拼版页会跨栏混排。
依赖 pymupdf＋rapidocr（旧包名 rapidocr-onnxruntime 也认，脚本自己回退）；装在解释器 site-packages 即可，或把含它们的目录指到 DOC_WORK_LIBS。
"""
import argparse, json, os, sys, time



def _find_libs():
    """PDF 扩展库目录：DOC_WORK_LIBS → 仓库 libs/ → 逐级向上找宿主常驻目录（最多 6 级）。"""
    v = os.environ.get('DOC_WORK_LIBS')
    if v:
        for p in v.split(os.pathsep):
            if p.strip() and os.path.isdir(p.strip()):
                return p.strip()
    here = os.path.dirname(os.path.abspath(__file__))
    d = here
    for _ in range(7):
        for cand in (os.path.join(d, 'libs'), os.path.join(d, '工具', 'doc-pylibs')):
            if os.path.isdir(cand):
                return cand
        nd = os.path.dirname(d)
        if nd == d:
            break
        d = nd
    return None

def _ocr_texts(res):
    r"""两种 rapidocr 的返回形状不同，统一成文本列表：
    新包 rapidocr(>=2) 给对象，读 res.txts；旧包 rapidocr-onnxruntime(1.x) 给 (rows, elapse)，row=[框, 文本, 分]。"""
    got = getattr(res, "txts", None)
    if got is None and isinstance(res, tuple) and res:
        res = res[0]
    if res is None:
        return []
    if got is not None:
        return list(got)
    return [r[1] for r in res if isinstance(r, (list, tuple)) and len(r) > 1]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("-o", "--outdir", required=True)
    ap.add_argument("--dpi", type=int, default=200)
    ap.add_argument("--pages", default=None, help="默认全部；逗号列表 1,2,3")
    a = ap.parse_args()
    libs = _find_libs()
    if libs:
        sys.path.insert(0, libs)
    try:
        import pymupdf
    except ImportError as e:
        print("FAIL: 缺常驻库 pymupdf（%s）——一键补: python scripts/docwk.py setup --core（配方见 references/environment.md）" % e)
        return 3
    RapidOCR = None
    OCR_MOD = None
    try:
        from rapidocr import RapidOCR as _R        # 新包名（requirements.txt 里的那个）
        RapidOCR, OCR_MOD = _R, "rapidocr"
    except ImportError:
        try:
            from rapidocr_onnxruntime import RapidOCR as _R   # 旧包名 rapidocr-onnxruntime，返回形状不同，见 _ocr_texts
            RapidOCR, OCR_MOD = _R, "rapidocr_onnxruntime"
        except ImportError:
            pass
    if RapidOCR is None:
        print("FAIL: 缺常驻库 rapidocr（新名 rapidocr / 旧名 rapidocr_onnxruntime 都试过）——一键补: python scripts/docwk.py setup（配方见 references/environment.md）")
        return 3
    if not os.path.exists(a.pdf):
        print("FAIL: 文件不存在: %s" % a.pdf)
        return 2
    os.makedirs(a.outdir, exist_ok=True)
    doc = pymupdf.open(a.pdf)
    want = ([int(x) for x in a.pages.split(",")] if a.pages else list(range(1, doc.page_count + 1)))
    eng = RapidOCR()
    t0 = time.time()
    rows, empty = [], []
    for i in want:
        page = doc[i - 1]
        png = os.path.join(a.outdir, "p%02d.png" % i)
        page.get_pixmap(dpi=a.dpi).save(png)
        tp = time.time()
        res = eng(png)
        lines = [str(x) for x in _ocr_texts(res) if str(x).strip()]
        tfn = os.path.join(a.outdir, "p%02d.txt" % i)
        with open(tfn, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))
        rows.append({"page": i, "lines": len(lines), "sec": round(time.time() - tp, 1)})
        if not lines:
            empty.append(i)
        print("  p%02d lines=%d sec=%.1f" % (i, len(lines), rows[-1]["sec"]))
    doc.close()
    total = sum(r["lines"] for r in rows)
    with open(os.path.join(a.outdir, "report.json"), "w", encoding="utf-8") as f:
        json.dump({"pdf": a.pdf.replace("\\", "/"), "dpi": a.dpi, "pages": rows,
                   "empty_pages": empty, "total_lines": total}, f, ensure_ascii=False, indent=1)
    print("OCR PAGES=%d LINES=%d EMPTY=%d ENGINE=%s 总用时=%.1fs" % (len(rows), total, len(empty), OCR_MOD, time.time() - t0))
    if total == 0:
        print("FAIL: 一页都没认出字——图像质量或非常规版面，报用户，别当成功交付")
        return 1
    print("PASS: 文本级抽取完成；版面/手写/印章不在保证范围")
    return 0


if __name__ == "__main__":
    sys.exit(main())