# -*- coding: utf-8 -*-
"""版式像素探测：从渲染图里量「线 / 行 / 居中 / 越界 / 行距」。

用来做"声明类问题读 OOXML、版式类问题读像素"里的后者；也可以在没开 Word 时
粗验一页的排版是否崩了（折行、越界、线长短不一、行距不齐）。

前提：PNG 是 Word 版式导出的（见 word_pagepng.ps1），不是 LO 直渲。

用法：
  python layout_probe.py page-0001.png
  python layout_probe.py page-0001.png --json
  python layout_probe.py page-0001.png --margin-mm 25 --min-line-px 200
"""
import sys, json, argparse
from PIL import Image

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


def probe(path, margin_mm=25.0, dark=150, light=235, min_line_px=200, ink=160, wrap_h=46):
    im = Image.open(path).convert("L")
    W, H = im.size
    px = im.load()
    mm = W / 210.0                      # A4 横向 210mm
    L, R = margin_mm * mm, (210 - margin_mm) * mm
    out = {"file": path, "size": [W, H], "px_per_mm": round(mm, 3),
           "margin_px": [round(L, 1), round(R, 1)]}

    # 长横线（连续暗像素段）
    lines = []
    for y in range(H):
        start = None
        for x in range(W):
            if px[x, y] < dark:
                if start is None:
                    start = x
            elif start is not None:
                if x - start > min_line_px:
                    lines.append((y, start, x - 1))
                start = None
        if start is not None and W - start > min_line_px:
            lines.append((y, start, W - 1))
    merged = []
    for y, a, b in sorted(lines):
        if merged and abs(merged[-1][0] - y) <= 2 and abs(merged[-1][1] - a) < 8 and abs(merged[-1][2] - b) < 8:
            continue
        merged.append((y, a, b))
    out["hlines"] = [{"y": y, "x0": a, "x1": b, "len_px": b - a + 1,
                      "len_mm": round((b - a + 1) / mm, 1),
                      "overflow_right_px": round(b - R, 1)} for y, a, b in merged]
    if merged:
        lens = [b - a + 1 for _, a, b in merged]
        rights = [b for _, _, b in merged]
        lefts = [a for _, a, _ in merged]
        out["hlines_summary"] = {"count": len(merged),
                                 "len_spread_px": max(lens) - min(lens),
                                 "right_spread_px": max(rights) - min(rights),
                                 "left_spread_px": max(lefts) - min(lefts)}

    # 长竖线（表格框线/列分隔线残留）
    vcols = []
    for x in range(W):
        start = None
        for y in range(H):
            if px[x, y] < light:
                if start is None:
                    start = y
            elif start is not None:
                if y - start > 80:
                    vcols.append((x, start, y - 1))
                start = None
    vm = []
    for x, a, b in vcols:
        if vm and abs(vm[-1][0] - x) <= 2:
            continue
        vm.append((x, a, b))
    out["vlines"] = [{"x": x, "y0": a, "y1": b, "len_px": b - a + 1} for x, a, b in vm]

    # 墨迹带（文字行）
    bands = []
    cur = None
    for y in range(H):
        xs = [x for x in range(W) if px[x, y] < ink]
        if xs:
            if cur is None:
                cur = [y, y, min(xs), max(xs)]
            else:
                cur[1] = y
                cur[2] = min(cur[2], min(xs))
                cur[3] = max(cur[3], max(xs))
        else:
            if cur:
                bands.append(cur)
                cur = None
    if cur:
        bands.append(cur)
    bands = [b for b in bands if b[1] - b[0] >= 2]
    rows = []
    for y0, y1, x0, x1 in bands:
        rows.append({"y0": y0, "y1": y1, "h_px": y1 - y0 + 1,
                     "x0": x0, "x1": x1, "center_off_px": round((x0 + x1) / 2 - W / 2, 1),
                     "wrapped": (y1 - y0 + 1) > wrap_h})
    out["rows"] = rows
    out["rows_summary"] = {"count": len(rows),
                           "wrapped_rows": sum(1 for r in rows if r["wrapped"]),
                           "over_left_px": min([r["x0"] for r in rows], default=None),
                           "over_right_px": round(max([r["x1"] for r in rows], default=0) - R, 1),
                           "line_gaps_px": [rows[i + 1]["y0"] - rows[i]["y0"] for i in range(len(rows) - 1)][:12]}
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("png")
    ap.add_argument("--margin-mm", type=float, default=25.0)
    ap.add_argument("--min-line-px", type=int, default=200)
    ap.add_argument("--dark", type=int, default=150)
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--wrap-h", type=int, default=46,
                    help="墨迹带高度超过该像素值判为折行（22pt 单行约 44px，默认 46）")
    ap.add_argument("--checks", default="all",
                    help="只看部分组，逗号分隔：hlines（横线/线端对齐）,vlines（竖线）,rows（文字行/折行）；默认 all")
    a = ap.parse_args()
    want = set((a.checks or "all").lower().split(","))
    unknown = want - {"all", "hlines", "vlines", "rows"}
    if unknown:
        print("（忽略未知 checks：%s；可用 hlines/vlines/rows/all）" % ",".join(sorted(unknown)))
    show_all = "all" in want or not (want - unknown)
    res = probe(a.png, a.margin_mm, a.dark, 235, a.min_line_px, 160, a.wrap_h)
    if a.json:
        print(json.dumps(res, ensure_ascii=False, indent=1))
        return 0
    print("图 %s  %dx%d px  %.3f px/mm  版心 x=%.0f..%.0f"
          % (res["file"].split("\\")[-1], res["size"][0], res["size"][1],
             res["px_per_mm"], res["margin_px"][0], res["margin_px"][1]))
    hs = res.get("hlines_summary")
    if (show_all or "hlines" in want) and hs:
        print("横线 %d 条：长度极差 %d px｜右端极差 %d px｜左端极差 %d px"
              % (hs["count"], hs["len_spread_px"], hs["right_spread_px"], hs["left_spread_px"]))
        for h in res["hlines"][:10]:
            print("   y=%4d  x=%4d..%4d  长 %.1fmm  右端越界 %+.1fpx"
                  % (h["y"], h["x0"], h["x1"], h["len_mm"], h["overflow_right_px"]))
    elif (show_all or "hlines" in want):
        print("横线：0 条（若本页应有下划线/表格框线，说明没画出来或被裁掉）")
    if show_all or "vlines" in want:
        print("竖线：%d 条%s" % (len(res["vlines"]),
              "" if res["vlines"] else "（无，正常页应无；出现说明表格框线未清除）"))
    if show_all or "rows" in want:
        rs = res["rows_summary"]
        print("文字行 %d 行：折行 %d 行｜最左 x=%s｜右端越界 %+.1fpx"
              % (rs["count"], rs["wrapped_rows"], rs["over_left_px"], rs["over_right_px"]))
        print("   行距(相邻行首 y 差, 前 12 个): %s" % rs["line_gaps_px"])
        for r in res["rows"][:12]:
            flag = "  <-- 高行(可能是折行或图片)" if r["wrapped"] else ""
            print("   y=%4d-%4d 高%2d  x=%4d..%4d  居中偏差 %+.1fpx%s"
                  % (r["y0"], r["y1"], r["h_px"], r["x0"], r["x1"], r["center_off_px"], flag))
    return 0


if __name__ == "__main__":
    sys.exit(main())
