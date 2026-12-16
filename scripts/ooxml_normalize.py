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

2026-12-16 WPS 适配：定序判据只看 wordprocessingml（w:）命名空间的子元素。
WPS 给 styles.xml 每个样式的 rPr 都补写 <w14:textFill>（word/2010/wordml 扩展位，位置合法），
而老写法只取 localname 比对——同一份文件用 Word 另存是 0 违规、经 WPS 存一遍就变 238 违规，
且「修复」会把这些合法元素挪到容器末尾，等于把合规标记改坏。现在扩展命名空间的子元素
原地不动、不计违规，只在输出里加一行 EXT 计数（让 WPS 痕迹看得见，但不判红）。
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


def scan_and_fix(root, fix, ext=None):
    r"""返回 (违规容器数, 明细列表)。fix=False 时只统计。

    ext 传 dict 就顺便累计扩展命名空间子元素的计数（键为 (容器, 前缀:局部名)）：
    那些是 w14:/wps:/mc: 一类的合法元素，不参与定序、不记违规（2026-12-16 WPS 适配新增）。"""
    bad = 0
    detail = []
    for tag, order in ORDER.items():
        idx = {t: i for i, t in enumerate(order)}
        for container in root.iter(q(tag)):
            allkids = [c for c in container if isinstance(c.tag, str)]
            own, slots = [], []
            for i, c in enumerate(allkids):
                if etree.QName(c).namespace == W:
                    own.append(c)
                    slots.append(i)
                elif ext is not None:
                    nm = "%s:%s" % (c.prefix or etree.QName(c).namespace, etree.QName(c).localname)
                    ext[(tag, nm)] = ext.get((tag, nm), 0) + 1
            kids = [etree.QName(c).localname for c in own]
            seq = [idx[k] for k in kids if k in idx]
            unknown = [k for k in kids if k not in idx]
            if seq == sorted(seq) and not unknown:
                continue
            bad += 1
            if len(detail) < 40:
                detail.append((tag, kids))
            if not fix:
                continue
            def key(item):
                i, c = item
                n = etree.QName(c).localname
                return (idx.get(n, len(order)), i)
            # 只把 w: 子元素在「它们原本占的那些槽位」上重排，扩展命名空间元素留在原地——
            # Word 写的 w14:textFill 合法位置就在 szCs 之后，老写法挪到末尾反而把它改坏。
            newkids = list(allkids)
            for pos, (_, c) in enumerate(sorted(enumerate(own), key=key)):
                newkids[slots[pos]] = c
            for c in allkids:
                container.remove(c)
            for c in newkids:
                container.append(c)
    return bad, detail


# W14 之外还有一类 WPS 常见产物：w:pPr 没排在 w:p 的第一个元素子节点位（ECMA-376 规定 pPr 必为首子）。
# 2026-12-16 实测：本机 KWPS 存盘往返没有触发这一形态（0 命中），但 dxpdf 与 docx-lab 都在真人产出的
# WPS 文件里记到过（TOC 段尤其多）。所以这里补两条：位置错了就修（搬回首位，安全、不丢内容）；
# 同名属性元素重复只报不删——删除类修复必须等消费方引擎点名（学 dxpdf 的闸门），
# 而且本机没有可复现样本，贸然自动删等于拿用户的格式赌一把。
SINGLETON = ('b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow',
             'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing',
             'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd',
             'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'jc', 'ind', 'outlineLvl', 'rFonts')


def scan_struct(root, fix, rep):
    r"""结构类判据：pPr 必须先是 w:p 的元素子节点；容器内同名属性元素不得重复。

    rep: dict，累计 'pPr非首子' / 'pPr非首子已修' / '属性元素重复' 三个计数。"""
    for p in root.iter(q('p')):
        kids = [c for c in p if isinstance(c.tag, str)]
        names = [etree.QName(c).localname for c in kids]
        if 'pPr' in names and names[0] != 'pPr':
            rep['pPr非首子'] = rep.get('pPr非首子', 0) + 1
            if fix:
                first = kids[names.index('pPr')]
                p.remove(first)
                kids[0].addprevious(first)
                rep['pPr非首子已修'] = rep.get('pPr非首子已修', 0) + 1
    for tag in ('rPr', 'pPr', 'tcPr', 'tblPr', 'sectPr'):
        for c in root.iter(q(tag)):
            seen = {}
            for k in c:
                if not isinstance(k.tag, str) or etree.QName(k).namespace != W:
                    continue
                nm = etree.QName(k).localname
                if nm not in SINGLETON:
                    continue
                if seen.get(nm):
                    rep['属性元素重复'] = rep.get('属性元素重复', 0) + 1
                else:
                    seen[nm] = 1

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
    ext_all = {}   # 扩展命名空间子元素计数（合法，不判红）——见模块头 WPS 适配说明
    struct_all = {}   # 结构类计数：pPr 非首子 / 属性元素重复
    for info, data in items:
        name = info.filename
        if name.startswith("word/") and name.endswith(".xml") and any(k in name for k in PARTS):
            root = etree.fromstring(data)
            bad, detail = scan_and_fix(root, fix=not a.check, ext=ext_all)
            rep = {}
            scan_struct(root, fix=not a.check, rep=rep)
            for kk, vv in rep.items():
                struct_all[kk] = struct_all.get(kk, 0) + vv
            total_bad += bad
            if (bad or rep.get("pPr非首子已修")) and not a.check:
                fixed += 1
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                _msg = "[%s] 违规容器 %d 个，已重排" % (name, bad)
                if rep.get("pPr非首子已修"):
                    _msg += "；pPr 搬回段首 %d 处" % rep["pPr非首子已修"]
                print(_msg + "，已写回。示例：")
                for tag, kids in detail[:3]:
                    print("    %s: %s" % (tag, kids))
        out_items.append((info, data))
    if struct_all:
        _pp = struct_all.get("pPr非首子", 0)
        _dup = struct_all.get("属性元素重复", 0)
        print("STRUCT pPr非首子=%d（已搬回段首 %d） 属性元素重复=%d（只报不删：删除要等消费方引擎点名）" % (_pp, struct_all.get("pPr非首子已修", 0), _dup))

    if ext_all:
        top = sorted(ext_all.items(), key=lambda kv: -kv[1])[:6]
        print("EXT 扩展命名空间子元素: " + " ".join("%s.%s x%d" % (t, n, c) for (t, n), c in top) +
              (" …" if len(ext_all) > 6 else "") +
              "（合法，不参与定序；WPS 常给每个样式的 rPr 补写 w14:textFill，见到别当违规）")
    print("违规容器合计: %d" % total_bad)
    if a.check:
        print("（--check 模式，未写入）")
        # pPr 不在段首是真违规（Word/WPS 都可能不吃），判红；
        # 属性元素重复只报不判红也不删——删除类修复要等消费方引擎点名，本机也没有可复现样本
        _sv = struct_all.get("pPr非首子", 0)
        return 0 if (total_bad == 0 and _sv == 0) else 1
    if total_bad == 0 and not struct_all.get("pPr非首子已修"):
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
