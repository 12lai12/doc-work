# -*- coding: utf-8 -*-
r"""setup_probe —— setup_pdf.ps1 的现成库探针/复核（自证契约：打印计数、缺库退 3）。

输出行：LIBSDIR= / HAVE=在的模块名 / MISSING=缺的模块名 / PROBE PASS|FAIL（计数 HAVE n/6）。
--size：打 USER_SITE= 与 USER_SITE_SIZE_MB=（setup_pdf 装完复核体积用）。
--core：改探核心档六模块（docx/openpyxl/pptx/lxml/PIL/fitz）；默认探 PDF 扩展六库。
rapidocr 两个包名都认（与 ocr_doc.py 的兼容分支一致）；fitz 与 pymupdf 互认。
"""
import sys, os, importlib.util
sys.dont_write_bytecode = True   # 后面要 import docwk——不禁用就在 scripts/ 落 .pyc，下一轮字节码卫生判据跨轮自咬（名册 probe-hygiene 格守这条）
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import site

CORE = ["docx", "openpyxl", "pptx", "lxml", "PIL", "fitz"]
PDF = ["fitz", "pdf2docx", "pdfplumber", "reportlab", "docxtpl", "rapidocr"]

if "--size" in sys.argv:
    p = site.getusersitepackages()
    t = sum(os.path.getsize(os.path.join(r, f)) for r, _, fs in os.walk(p) for f in fs) if os.path.isdir(p) else 0
    print("USER_SITE=%s" % p)
    print("USER_SITE_SIZE_MB=%.1f" % (t / 1048576.0))
    sys.exit(0)


def _spec(m):
    if importlib.util.find_spec(m):
        return True
    if m == "rapidocr":
        return bool(importlib.util.find_spec("rapidocr_onnxruntime"))
    if m == "fitz":
        return bool(importlib.util.find_spec("pymupdf"))
    return False


try:
    import docwk
    libs = docwk._pylibs()
except Exception:
    libs = None
if libs and libs not in sys.path:
    sys.path.insert(0, libs)
need = CORE if "--core" in sys.argv else PDF
have = [m for m in need if _spec(m)]
miss = [m for m in need if m not in have]
print("LIBSDIR=%s" % libs)
print("HAVE=%s" % ",".join(have))
print("MISSING=%s" % ",".join(miss))
print("PROBE %s HAVE=%d/%d" % ("PASS" if not miss else "FAIL", len(have), len(need)))
sys.exit(0 if not miss else 3)
