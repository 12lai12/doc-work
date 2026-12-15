# -*- coding: utf-8 -*-
"""OOXML 子元素定序规范化 / 校验。

为什么需要：手写（python-docx 之外）插入 w:spacing / w:ind / w:b 时很容易破坏
CT_PPr / CT_RPr / CT_TblPr 的规定顺序，Word 会静默忽略违序元素（行距不生效、
加粗丢失、表格宽度异常），LibreOffice 则可能整段重排。

用法：
  python ooxml_normalize.py 文件.docx            # 就地规范化（写回）
  python ooxml_normalize.py 文件.docx --check    # 只检查，不写；有违规退出码 1
  python ooxml_normalize.py 文件.docx -o 另存.docx    # 修完另存，不动原件
python ooxml_normalize.py 文件.docx --fix      # 与缺省等价：显式声明「要修」（旗标为对齐总入口而加）
幂等：重复执行不会再次改动。
"""
import sys, zipfile, os, argparse, shutil
from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_helpers import ORDER

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
PARTS = ("document", "styles", "header", "footer", "footnotes", "endnotes")


def q(t):
    return "{%s}%s" % (W, t)


def scan_and_fix(root, fix):
    """返回 (违规容器数, 明细列表)。fix=False 时只统计。"""
    bad = 0
    detail = []
    for tag, order in ORDER.items():
        idx = {t: i for i, t in enumerate(order)}
        for container in root.iter(q(tag)):
            kids = [etree.QName(c).localname for c in container if isinstance(c.tag, str)]
            seq = [idx[k] for k in kids if k in idx]
            unknown = [k for k in kids if k not in idx]
            if seq == sorted(seq) and not unknown:
                continue
            bad += 1
            if len(detail) < 40:
                detail.append((tag, kids))
            if not fix:
                continue
            children = [c for c in container if isinstance(c.tag, str)]
            def key(item):
                i, c = item
                n = etree.QName(c).localname
                return (idx.get(n, len(order)), i)
            for c in children:
                container.remove(c)
            for _, c in sorted(enumerate(children), key=key):
                container.append(c)
    return bad, detail


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("-o", "--output", help="另存路径；缺省就地覆盖")
    ap.add_argument("--check", action="store_true", help="只检查不修改")
    ap.add_argument("--fix", action="store_true",
                    help="显式声明「要修」。缺省行为本来就是修，这个旗标只为与总入口 docwk.py normalize 的参数集对齐"
                         "（2026-12-15 外部评测 P1-2：入口透传 --fix 而底层不认，导致「修」经入口不可达）")
    a = ap.parse_args()
    if a.check and a.fix:
        print("--check 与 --fix 互斥（前者只查、后者只修）")
        return 2
    if not os.path.exists(a.input):
        print("找不到文件: %s" % a.input)
        return 2
    z = zipfile.ZipFile(a.input)
    items = [(info, z.read(info.filename)) for info in z.infolist()]
    z.close()
    total_bad = 0
    fixed = 0
    out_items = []
    for info, data in items:
        name = info.filename
        if name.startswith("word/") and name.endswith(".xml") and any(k in name for k in PARTS):
            root = etree.fromstring(data)
            bad, detail = scan_and_fix(root, fix=not a.check)
            total_bad += bad
            if bad and not a.check:
                fixed += 1
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                print("[%s] 违规容器 %d 个，已重排；示例：" % (name, bad))
                for tag, kids in detail[:3]:
                    print("    %s: %s" % (tag, kids))
        out_items.append((info, data))
    print("违规容器合计: %d" % total_bad)
    if a.check:
        print("（--check 模式，未写入）")
        return 0 if total_bad == 0 else 1
    if total_bad == 0:
        print("无需修改")
        return 0
    dst = a.output or a.input
    tmp = dst + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for info, data in out_items:
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zo.writestr(zi, data)
    shutil.move(tmp, dst)
    print("已规范化 %d 个 XML 部件 -> %s" % (fixed, dst))
    return 0


if __name__ == "__main__":
    sys.exit(main())
