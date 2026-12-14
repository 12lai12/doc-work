#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""PDF 读原件三件套：页数/元数据、逐页文本（去空白字数+全文落盘）、内嵌图落盘，汇总 report.json。

用法:
    python pdf_probe.py 原件.pdf -o 抽包目录 [--libs <pylibs目录>]

主引擎 pypdf；遇坏 xref/非标导出（pypdf 直接抛异常）自动换 pymupdf 重跑并打 ENGINE=fitz(fallback)，
两把都读不动才 FAIL 退 3——不再向使用者甩 traceback（坏 xref 实测复现过两次）。
判据口径见 references/formats/pdf.md「定标·三件套」。
"""
import argparse
import json
import os
import re
import sys


def _meta_of(md):
    meta = {}
    try:
        for k, v in (md or {}).items():
            meta[str(k)] = str(v)
    except Exception as e:  # 元数据坏损不致命
        meta = {"error": str(e)}
    return meta


def collect_pypdf(a):
    from pypdf import PdfReader
    reader = PdfReader(a.pdf)   # 非标 xref 在这里就会抛——由调用方接住转 fitz
    n = len(reader.pages)
    n += 0
    pages = []
    total_imgs = 0
    for i, page in enumerate(reader.pages):
        text_err = None
        try:
            text = page.extract_text() or ""
        except Exception as e:
            text, text_err = "", str(e)
        tfn = os.path.join(a.outdir, "p%02d.txt" % (i + 1))
        with open(tfn, "w", encoding="utf-8") as f:
            f.write(text)
        imgs = []
        try:
            for j, im in enumerate(page.images):
                ext = os.path.splitext(str(im.name))[1] or ".img"
                fn = os.path.join(a.outdir, "p%02d_img%02d%s" % (i + 1, j, ext))
                with open(fn, "wb") as g:
                    g.write(im.data)
                imgs.append({"file": os.path.basename(fn), "bytes": len(im.data), "src_name": str(im.name)})
        except Exception as e:
            imgs.append({"error": str(e)})
        total_imgs += sum(1 for x in imgs if "error" not in x)
        rec = {"page": i + 1, "chars_no_ws": len(re.sub(r"\s+", "", text)),
               "text_file": os.path.basename(tfn), "images": imgs}
        if text_err:
            rec["text_error"] = text_err
        pages.append(rec)
    return {"pdf": a.pdf.replace("\\", "/"), "engine": "pypdf", "pages": n,
            "metadata": _meta_of(getattr(reader, "metadata", None)),
            "image_total": total_imgs, "page_report": pages}


def collect_fitz(a):
    import pymupdf
    doc = pymupdf.open(a.pdf)
    n = doc.page_count
    pages = []
    total_imgs = 0
    for i in range(n):
        page = doc[i]
        text_err = None
        try:
            text = page.get_text() or ""
        except Exception as e:
            text, text_err = "", str(e)
        tfn = os.path.join(a.outdir, "p%02d.txt" % (i + 1))
        with open(tfn, "w", encoding="utf-8") as f:
            f.write(text)
        imgs = []
        try:
            for j, info in enumerate(page.get_images(full=True)):
                xref = info[0]
                fn = os.path.join(a.outdir, "p%02d_img%02d.png" % (i + 1, j))
                try:
                    pix = pymupdf.Pixmap(doc, xref)
                    if pix.n - pix.alpha > 3:
                        pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                    pix.save(fn)
                    pix = None
                    imgs.append({"file": os.path.basename(fn), "bytes": os.path.getsize(fn),
                                 "src_name": "xref:%d" % xref})
                except Exception as e:
                    imgs.append({"error": str(e)})
        except Exception as e:
            imgs.append({"error": str(e)})
        total_imgs += sum(1 for x in imgs if "error" not in x)
        rec = {"page": i + 1, "chars_no_ws": len(re.sub(r"\s+", "", text)),
               "text_file": os.path.basename(tfn), "images": imgs}
        if text_err:
            rec["text_error"] = text_err
        pages.append(rec)
    rep = {"pdf": a.pdf.replace("\\", "/"), "engine": "fitz", "pages": n,
           "metadata": _meta_of(doc.metadata), "image_total": total_imgs, "page_report": pages}
    doc.close()
    return rep


def report_and_print(a, rep):
    rfp = os.path.join(a.outdir, "report.json")
    with open(rfp, "w", encoding="utf-8") as f:
        json.dump(rep, f, ensure_ascii=False, indent=1)
    print("PAGES=%d IMAGES=%d REPORT=%s" % (rep["pages"], rep["image_total"], rfp))
    for p in rep["page_report"]:
        print("  p%02d chars=%s imgs=%s%s" % (
            p["page"], p.get("chars_no_ws", "?"), len([x for x in p.get("images", []) if "error" not in x]),
            (" ERR:" + p["text_error"]) if p.get("text_error") else ""))
    bad_text = sum(1 for p in rep["page_report"] if p.get("text_error") or p.get("chars_no_ws") == 0)
    print("TEXT_EMPTY_OR_ERR=%d（整册为 0 也可能正常；逐页 0 字＝扫描图像层，OCR 超范围，报用户）" % bad_text)
    return 0



def _find_libs():
    """pypdf / pymupdf 等扩展库目录：DOC_WORK_LIBS → 仓库 libs/ → 逐级向上找宿主常驻目录。"""
    v = os.environ.get('DOC_WORK_LIBS')
    if v:
        for p in v.split(os.pathsep):
            if p.strip() and os.path.isdir(p.strip()):
                return p.strip()
    d = os.path.dirname(os.path.abspath(__file__))
    for _ in range(7):
        for cand in (os.path.join(d, 'libs'), os.path.join(d, '工具', 'doc-pylibs')):
            if os.path.isdir(cand):
                return cand
        nd = os.path.dirname(d)
        if nd == d:
            break
        d = nd
    return None

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("-o", "--outdir", required=True)
    ap.add_argument("--libs", default=None, help="pip --target 安装的 pypdf 所在目录")
    a = ap.parse_args()

    if not a.libs:
        a.libs = _find_libs()   # DOC_WORK_LIBS → 仓库 libs/ → 逐级向上（见 --libs）
    if a.libs:
        sys.path.insert(0, a.libs)
    if not os.path.exists(a.pdf):
        print("FAIL: 文件不存在: %s" % a.pdf)
        return 2

    os.makedirs(a.outdir, exist_ok=True)
    try:
        rep = collect_pypdf(a)
        print("ENGINE=pypdf")
        return report_and_print(a, rep)
    except Exception as pe:
        print("PYPDF_FAIL: %s: %s" % (type(pe).__name__, str(pe)[:200]))
    try:
        rep = collect_fitz(a)
        print("ENGINE=fitz(fallback)")
        return report_and_print(a, rep)
    except Exception as fe:
        print("FAIL: pypdf 与 pymupdf 都读不动: %s: %s" % (type(fe).__name__, str(fe)[:200]))
        print("（加密 PDF／扫描件属超出能力，报用户换路，别现场试错）")
        return 3


if __name__ == "__main__":
    sys.exit(main())