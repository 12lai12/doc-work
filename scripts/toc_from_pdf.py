# -*- coding: utf-8 -*-
"""从 Kit 转出的 PDF 里读 /Outlines 书签，输出 {一级标题文本: 物理页码}。
用法: toc_parse.py <pdf> <out.json>
"""
import sys, re, json, zlib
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
        # 退路：文档里 /Pages 通常最后一个
        cands = [n for n, b in objs.items() if b'/Type/Pages' in b]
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
    result = []
    if root is not None:
        def walk_outline(num, lvl, depth=0):
            body = objs.get(num, b'')
            tm = re.search(rb'/Title\s*(<[^>]*>|\((?:[^()\\]|\\.)*\))', body)
            title = decode_title(tm.group(1)) if tm else ''
            dest = re.search(rb'/Dest\s*\[\s*(\d+)\s+0\s+R', body)
            if dest is None:
                a = re.search(rb'/Dest\s*(\d+)\s+0\s+R', body)
                if a:
                    ref = int(a.group(1))
                    nxt = objs.get(ref, b'')
                    dest = re.search(rb'/\[\s*(\d+)\s+0\s+R', nxt)
            pg = pindex.get(int(dest.group(1))) if dest else None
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
    print('pages', len(pages), 'outline items', len(result))
    for r in result[:6]:
        print(' ', r['level'], r['page'], r['title'][:40])

if __name__ == '__main__':
    main()
