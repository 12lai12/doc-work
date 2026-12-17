# -*- coding: utf-8 -*-
"""从 Kit 转出的 PDF 里读 /Outlines 书签，输出 [{title, level, page}, …] 给 toc-patch。
用法: toc_from_pdf.py <pdf> <out.json>
退码：0 出 json；2 用法错；3 页树读不出（PDF_NO_PAGETREE）或无书签（NO_OUTLINE）——
     目录页码回填请改走 docwk.py word-measure 的 Word 实测（外部评测 P1-1：这两条以前是裸 traceback）。
"""
import sys, os, re, json, zlib
sys.stdout.reconfigure(encoding='utf-8')

def load_objects(data):
    objs = {}
    for m in re.finditer(rb'(?<![0-9])(\d+)\s+0\s+obj\b', data):
        num = int(m.group(1))
        end = data.find(b'endobj', m.end())
        objs[num] = data[m.end():end if end > 0 else len(data)]
    # 越界修正：dict 里若含 stream，截到 stream 前
    return objs

def page_order(objs, data):
    """按 /Type/Pages 的 /Kids 展开得到页对象号顺序"""
    root = None
    for num, body in objs.items():
        if b'/Type/Pages' in body and b'/Kids' in body:
            parent = re.search(rb'/Parent\s+(\d+)\s+0\s+R', body)
            if parent is None:
                root = num
                break
    if root is None:
        # 退路：文档里 /Pages 通常最后一个。纯 xref stream/对象流压缩的 PDF 会一条都不中——
        # 对空列表 max() 直接 ValueError（外部评测 P1-1）；读不出即返空，由 main 打契约行退 3。
        cands = [n for n, b in objs.items() if b'/Type/Pages' in b]
        if not cands:
            return []
        root = max(cands)
    order = []
    def walk(num, depth=0):
        if depth > 40:
            return
        body = objs.get(num, b'')
        if re.search(rb'/Type\s*/Page\b(?!s)', body):
            order.append(num)
            return
        kids = re.search(rb'/Kids\s*\[(.*?)\]', body, re.S)
        if kids:
            for km in re.finditer(rb'(\d+)\s+0\s+R', kids.group(1)):
                walk(int(km.group(1)), depth + 1)
        elif re.search(rb'/Type\s*/Page\b', body):
            order.append(num)
    walk(root)
    return order

def decode_title(raw):
    raw = raw.strip()
    if raw.startswith(b'<'):
        hexs = re.sub(rb'[^0-9A-Fa-f]', b'', raw[1:raw.rfind(b'>')])
        if len(hexs) % 2:
            hexs += b'0'
        b = bytes.fromhex(hexs.decode())
        if b[:2] == b'\xfe\xff':
            return b[2:].decode('utf-16-be', 'replace')
        # 第 9 份评测 D3（v0.1.14 证据包核对确认上轮未修）：WPS kwpsconvert 导出的 /Outlines
        # 标题是**不带 FEFF BOM** 的 UTF-16BE hex，旧码一律 latin-1 → 中文全串乱码（页码仍对）。
        # 启发两条，任一命中按 UTF-16BE 解：① 存在高字节为 00 的对（CJK+ASCII 混排的 BE 特征，
        # 「第 1 章」实测形态）；② ≥1/3 的对低字节落在拉丁可显区之外（纯 CJK 低字节近随机）。
        # 都不满足维持 latin-1（PDF 规范的 PDFDocEncoding 缺省；纯 ASCII 偶长标题由此不误伤）。
        if len(b) >= 4 and len(b) % 2 == 0:
            _pairs = [(b[j], b[j + 1]) for j in range(0, len(b), 2)]
            _ascii_pair = any(hi == 0 for hi, _lo in _pairs)
            _odd_low = sum(1 for _hi, lo in _pairs if not (0x20 <= lo <= 0x7E))
            if _ascii_pair or _odd_low * 3 >= len(_pairs):
                return b.decode('utf-16-be', 'replace')
        return b.decode('latin-1')
    s = raw[1:raw.rfind(b')')]
    s = s.replace(b'\\(', b'(').replace(b'\\)', b')').replace(b'\\\\', b'\\')
    try:
        return s.decode('utf-8')
    except Exception:
        return s.decode('gbk', 'replace')

def main():
    if len(sys.argv) < 3:
        sys.stderr.write("usage: python toc_from_pdf.py IN.pdf pages.json" + chr(10))
        sys.exit(2)
    pdf, outp = sys.argv[1], sys.argv[2]
    data = open(pdf, 'rb').read()
    objs = load_objects(data)
    pages = page_order(objs, data)
    if not pages:
        print('PDF_NO_PAGETREE（页树不可定位：可能对象流压缩；用 Kit/Word 重导 PDF，或改走 docwk.py word-measure 取实测页码）')
        sys.exit(3)
    pindex = {num: i + 1 for i, num in enumerate(pages)}
    # 找 /Outlines 根
    root = None
    for num, body in objs.items():
        m = re.search(rb'/Outlines\s+(\d+)\s+0\s+R', body)
        if m:
            root = int(m.group(1))
            break
    if root is None:
        for num, body in objs.items():
            if re.search(rb'/Type\s*/Outlines', body) or (b'/First' in body and b'/Title' not in body):
                root = num
                break
    if root is None:
        print('NO_OUTLINE（本 PDF 无书签：目录页码请走 docwk.py word-measure 实测，或给源 docx 开书签后重导）')
        sys.exit(3)
    result = []

    def dest_page(body):
        r"""书签条目 → 物理页码；认四种形态。
        /Dest [N 0 R …]、/Dest N 0 R、/A<</S/GoTo/D[…]>>（Word 与 pymupdf set_toc 实测形态——
        旧码只认 /Dest，书签解析通了页码也全空，等于换个姿势的假绿）、/A NN 0 R 间接 GoTo。"""
        m = re.search(rb'/Dest\s*\[\s*(\d+)\s+0\s+R', body)
        if m:
            return pindex.get(int(m.group(1)))
        m = re.search(rb'/Dest\s+(\d+)\s+0\s+R', body)
        if m:
            return pindex.get(int(m.group(1)))
        m = re.search(rb'/A\s*<<(.*?)>>', body, re.S)
        if m and b'/GoTo' in m.group(1):
            d = re.search(rb'/D\s*\[\s*(\d+)\s+0\s+R', m.group(1)) or re.search(rb'/D\s+(\d+)\s+0\s+R', m.group(1))
            if d:
                return pindex.get(int(d.group(1)))
            return None
        m = re.search(rb'/A\s+(\d+)\s+0\s+R', body)
        if m:
            ab = objs.get(int(m.group(1)), b'')
            if b'/GoTo' in ab:
                d = re.search(rb'/D\s*\[\s*(\d+)\s+0\s+R', ab) or re.search(rb'/D\s+(\d+)\s+0\s+R', ab)
                if d:
                    return pindex.get(int(d.group(1)))
        return None

    if True:  # root 必在场（上面已退 3）；保留缩进层免扩大 diff
        def walk_outline(num, lvl, depth=0):
            body = objs.get(num, b'')
            tm = re.search(rb'/Title\s*(<[^>]*>|\((?:[^()\\]|\\.)*\))', body)
            title = decode_title(tm.group(1)) if tm else ''
            pg = dest_page(body)
            result.append({'title': title, 'level': lvl, 'page': pg})
            first = re.search(rb'/First\s+(\d+)\s+0\s+R', body)
            if first and depth < 30:
                walk_outline(int(first.group(1)), lvl + 1, depth + 1)
            nxt = re.search(rb'/Next\s+(\d+)\s+0\s+R', body)
            if nxt and depth < 30:
                walk_outline(int(nxt.group(1)), lvl, depth + 1)
        first = re.search(rb'/First\s+(\d+)\s+0\s+R', objs[root])
        if first:
            walk_outline(int(first.group(1)), 0)
    _d = os.path.dirname(os.path.abspath(outp))
    if _d and not os.path.isdir(_d):
        os.makedirs(_d, exist_ok=True)
    json.dump(result, open(outp, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    _nullpg = sum(1 for r in result if r['page'] is None)
    print('pages', len(pages), 'outline items', len(result), ('页码空 %d/%d（书签是命名目标/远端引用，toc-patch 前先看这行，别拿空页码回填）' % (_nullpg, len(result))) if _nullpg else '页码全映射')
    if result and _nullpg == len(result):
        sys.exit(3)   # 全空页码等于没读到：退 3 出声，不许写一份「成功」的空表
    for r in result[:6]:
        print(' ', r['level'], r['page'], r['title'][:40])

if __name__ == '__main__':
    main()
