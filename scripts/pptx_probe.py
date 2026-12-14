# -*- coding: utf-8 -*-
r"""pptx_probe —— PPT 的结构清单（不渲图、不开 PowerPoint）。

它回答三个问题：这套模板有什么（母版/版式/占位符/主题字体）、这份稿子用了什么、哪些地方
一眼可疑。判据口径见 references/formats/pptx.md。

用法：
  python pptx_probe.py IN.pptx [-o spec.json] [--detail]
"""
import sys, os, json, collections

try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass

from pptx import Presentation
from pptx.util import Emu


def emu2in(v):
    return round(v / 914400.0, 2) if v is not None else None


def layout_placeholders(layout):
    out = []
    for ph in layout.placeholders:
        out.append({"idx": ph.placeholder_format.idx, "type": str(ph.placeholder_format.type).split(' ')[0],
                    "name": ph.name})
    return out


def shape_brief(sh):
    d = {"name": sh.name, "type": str(sh.shape_type).split(' ')[0]}
    try:
        d["geom"] = [emu2in(sh.left), emu2in(sh.top), emu2in(sh.width), emu2in(sh.height)]
    except Exception:
        d["geom"] = None
    d["ph"] = bool(sh.is_placeholder)
    if sh.is_placeholder:
        d["ph_idx"] = sh.placeholder_format.idx
    txt = ""
    if sh.has_text_frame:
        txt = (sh.text_frame.text or "").strip()
        d["chars"] = len(txt)
        d["text"] = txt[:40]
        sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
        if sizes:
            d["sizes"] = sorted(set(round(s, 1) for s in sizes))
    if sh.has_chart:
        d["chart"] = True
    if sh.has_table:
        d["table"] = [len(sh.table.rows), len(sh.table.columns)]
    if sh.shape_type == 13:      # PICTURE
        try:
            px = sh.image.size
            w_in = sh.width / 914400.0
            d["image"] = {"px": [px[0], px[1]], "dpi": round(px[0] / w_in) if w_in else None,
                          "ext": sh.image.ext}
        except Exception:
            pass
    return d


def spec_of(path, detail=False):
    prs = Presentation(path)
    L = {"file": os.path.basename(path),
         "slides": len(prs.slides),
         "size": {"w_in": round(prs.slide_width / 914400.0, 2), "h_in": round(prs.slide_height / 914400.0, 2)},
         "masters": len(prs.slide_masters)}
    layouts = []
    for m in prs.slide_masters:
        for lay in m.slide_layouts:
            layouts.append({"name": lay.name, "placeholders": layout_placeholders(lay)})
    L["layouts"] = layouts
    use = collections.Counter()
    fonts = set()
    per_slide = []
    ph_empty = []
    tot_ph = 0
    cnt = {"pictures": 0, "autoshapes": 0, "textboxes": 0}
    for i, s in enumerate(prs.slides, 1):
        use[s.slide_layout.name] += 1
        shapes = []
        chars = 0
        for sh in s.shapes:
            b = shape_brief(sh)
            shapes.append(b)
            if b["type"] == "PICTURE":
                cnt["pictures"] += 1
            elif b["type"] == "AUTO_SHAPE":
                cnt["autoshapes"] += 1
            elif b["type"] == "TEXT_BOX":
                cnt["textboxes"] += 1
            chars += b.get("chars", 0) or 0
            if sh.is_placeholder:
                tot_ph += 1
                if not (sh.has_text_frame and (sh.text_frame.text or "").strip()):
                    ph_empty.append({"slide": i, "name": sh.name, "idx": b.get("ph_idx")})
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        nm = r.font.name
                        if nm:
                            fonts.add(nm)
        per_slide.append({"i": i, "layout": s.slide_layout.name, "chars": chars,
                          "placeholders": sum(1 for b in shapes if b["ph"]),
                          "shapes": shapes if detail else shapes[:6]})
    L["layout_usage"] = dict(use)
    L["fonts"] = sorted(fonts)
    L["counts"] = {"placeholders": tot_ph, "empty_placeholders": len(ph_empty),
                   "pictures": cnt["pictures"], "autoshapes": cnt["autoshapes"],
                   "textboxes": cnt["textboxes"]}
    L["empty_placeholders"] = ph_empty[:20]
    L["blank_ratio"] = round(use.get("Blank", 0) / max(1, len(prs.slides)), 2)
    L["slides_detail"] = per_slide
    return L


def main(argv):
    if len(argv) < 2 or argv[1] in ('-h', '--help'):
        print(__doc__)
        return 0 if len(argv) > 1 else 2
    src = argv[1]
    if not os.path.exists(src):
        sys.stderr.write('找不到文件: %s\n' % src)
        return 2
    spec = spec_of(src, detail=('--detail' in argv))
    js = json.dumps(spec, ensure_ascii=False, indent=1)
    if '-o' in argv:
        out = argv[argv.index('-o') + 1]
        _d = os.path.dirname(os.path.abspath(out))
        if _d and not os.path.isdir(_d):
            os.makedirs(_d, exist_ok=True)
        open(out, 'w', encoding='utf-8').write(js)
        print('wrote ' + out)
    c = spec['counts']
    print('SLIDES=%d SIZE=%.2fx%.2fin LAYOUTS=%d USED=%s' % (
        spec['slides'], spec['size']['w_in'], spec['size']['h_in'],
        len(spec['layouts']), json.dumps(spec['layout_usage'], ensure_ascii=False)))
    print('SCANNED ph=%d empty_ph=%d pic=%d auto=%d tbox=%d blank_ratio=%.2f fonts=%s' % (
        c['placeholders'], c['empty_placeholders'], c['pictures'], c['autoshapes'],
        c['textboxes'], spec['blank_ratio'], ','.join(spec['fonts'][:6])))
    if '-o' not in argv:
        print(js)
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv))