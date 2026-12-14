# -*- coding: utf-8 -*-
"""从参考文档（教材/样例/别人的成稿）里按文档顺序导出图片，并给出「图片 ↔ 上下文/图注」对照表。

用途：写整册文档缺图时，先翻参考文档——参考教材、模板、既有成稿里往往已经有
现成的真图（实物效果图、位置摆放图、界面截图），比自己画的可信得多。

输出（都在 -o 目录）：
  imageN.png ...     原始图片
  images.md          对照表：序号 / 文件 / 尺寸 / 前文 / 后文（多为图注）
  manifest.json      机器可读版本

用法：
  python ref_images.py 参考.docx -o 抽图目录
  python ref_images.py 参考.docx -o 抽图目录 --min-px 200    # 过滤小图标
"""
import sys, os, json, zipfile, argparse
from lxml import etree

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def q(t):
    return "{%s}%s" % (W, t)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--min-px", type=int, default=0, help="短边小于该值时跳过（过滤小图标）")
    a = ap.parse_args()
    if not os.path.exists(a.docx):
        print("找不到文件: %s" % a.docx)
        return 2
    os.makedirs(a.out, exist_ok=True)
    z = zipfile.ZipFile(a.docx)
    try:
        rels = etree.fromstring(z.read("word/_rels/document.xml.rels"))
    except KeyError:
        print("不是标准 docx（缺 document.xml.rels）")
        return 2
    rmap = {rel.get("Id"): rel.get("Target") for rel in rels}
    root = etree.fromstring(z.read("word/document.xml"))
    body = root.find(q("body"))

    seq = []
    for ch in body:
        tag = etree.QName(ch).localname
        if tag == "p":
            txt = "".join(t.text or "" for t in ch.iter(q("t"))).strip()
            imgs = []
            for blip in ch.iter("{%s}blip" % A):
                rid = blip.get("{%s}embed" % R)
                if rid in rmap:
                    imgs.append(os.path.basename(rmap[rid]))
            if txt:
                seq.append(("text", txt))
            for i in imgs:
                seq.append(("img", i))
        elif tag == "tbl":
            cells = ["".join(t.text or "" for t in c.iter(q("t")))[:40] for c in ch.iter(q("tc"))]
            seq.append(("table", " | ".join(cells[:4])))

    media = {}
    for n in z.namelist():
        if n.startswith("word/media/") and not n.endswith("/"):
            media[os.path.basename(n)] = z.read(n)
    z.close()

    from PIL import Image
    rows = []
    idx = 0
    for i, (kind, val) in enumerate(seq):
        if kind != "img":
            continue
        idx += 1
        data = media.get(val)
        if data is None:
            continue
        target = os.path.join(a.out, val)
        with open(target, "wb") as f:
            f.write(data)
        try:
            with Image.open(target) as im:
                w, h = im.size
        except Exception:
            w = h = 0
        if a.min_px and min(w, h) < a.min_px:
            os.remove(target)
            continue
        before = next((v for k, v in reversed(seq[:i]) if k == "text"), "")
        after = next((v for k, v in seq[i + 1:] if k == "text"), "")
        rows.append({"no": idx, "file": val, "w": w, "h": h,
                     "before": before[:70], "after": after[:70]})

    md = ["# 参考文档图片清单", "", "来源文件：" + os.path.basename(a.docx), "",
          "| # | 文件 | 尺寸 | 前文 | 后文（多为图注） |", "|---|---|---|---|---|"]
    for r in rows:
        md.append("| %d | %s | %dx%d | %s | %s |"
                  % (r["no"], r["file"], r["w"], r["h"],
                     r["before"].replace("|", "/"), r["after"].replace("|", "/")))
    with open(os.path.join(a.out, "images.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
    with open(os.path.join(a.out, "manifest.json"), "w", encoding="utf-8") as f:
        json.dump(rows, f, ensure_ascii=False, indent=1)

    print("导出图片 %d 张 -> %s" % (len(rows), a.out))
    for r in rows:
        print("  %-16s %4dx%-4d  后文: %s" % (r["file"], r["w"], r["h"], r["after"][:44]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
