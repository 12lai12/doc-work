import sys, os, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from collect_spec import spec_of

NL = chr(10)
# 规格表里要比对的字段路径 -> 人类可读项名
CHECKS = [
    ("heading.l1.count", "一级标题数"),
    ("heading.l1.size", "一级字号"),
    ("heading.l1.ea", "一级中文字体"),
    ("heading.l2.count", "二级标题数"),
    ("heading.l2.size", "二级字号"),
    ("body.size", "正文字号"),
    ("body.line", "正文行距"),
    ("body.lineRule", "行距规则"),
    ("body.firstLineChars", "首行缩进"),
    ("body.ea", "正文中文字体"),
    ("caption.size", "图注字号"),
    ("caption.jc", "图注对齐"),
    ("toc.entries", "目录条目数"),
    ("toc.leader", "目录点前导"),
    ("toc.line", "目录行距"),
    ("toc.tab_pos", "目录右制表位"),
    ("page_field_parts", "PAGE 域所在部件"),
    ("counts.mixed_paren", "混合括号"),
    ("counts.double_punct", "双标点"),
    ("outline_missing", "缺大纲级别的标题"),
    ("ppr_order_bad", "pPr 定序违规"),
    ("sections", "节数"),
    ("figures.uncited", "未被正文引用的图"),
    ("unrecognized.count", "未识别图注/文本框"),
    ("cover.fields_missing", "封面缺必备字段"),
]


def dig(d, path):
    cur = d
    for k in path.split("."):
        if not isinstance(cur, dict) or k not in cur:
            return None
        cur = cur[k]
    return cur


def fmt(v):
    if isinstance(v, list):
        return "[" + str(len(v)) + "]" + (",".join(str(x) for x in v[:3]) if v else "")
    return str(v)


def main(argv):
    if len(argv) < 3:
        sys.stderr.write("usage: python audit_docx.py spec.json OUT.docx [MORE.docx ...]" + NL)
        return 2
    spec = json.load(open(argv[1], encoding="utf-8"))
    fails = 0
    rows = []
    for path in argv[2:]:
        got = spec_of(path)
        name = os.path.basename(path)
        for pth, label in CHECKS:
            want, have = dig(spec, pth), dig(got, pth)
            if want is None:
                continue
            ok = (want == have)
            if pth.startswith("counts.") or pth in ("outline_missing", "ppr_order_bad", "figures.uncited"):
                ok = (have == want) if not isinstance(want, int) else (have == want)
            if not ok:
                fails += 1
            rows.append((name, label, "PASS" if ok else "FAIL", fmt(want), fmt(have)))
        extra = [r for r in rows if r[0] == name and r[2] == "FAIL"]
        print("==== " + name + "  段=" + str(got["paragraphs"]) + "  表=" + str(got["tables"]) +
              "  图=" + str(got["images"]) + "  正文汉字=" + str(got["counts"]["hanzi_body"]) +
              "  代码段=" + str(got["body"]["code_paras"]) + "  FAIL=" + str(len(extra)))
        for r in rows:
            if r[0] == name:
                print("   " + r[2] + "  " + r[1] + "  期望=" + r[3] + "  实得=" + r[4])
        cov = got.get("cover") or {}
        un = got.get("unrecognized") or {}
        print("   覆盖: 断言 " + str(len(CHECKS)) + " 项 | 封面 " + ("有" if cov.get("detected") else "无") +
              "（填空线=" + str(cov.get("line_style")) + "）| 未识别 " + str(un.get("count")) +
              " | 断言判不了、须渲图判定的面: 封面线端对齐 / 表格边框实线 / 图注样式")
    print(NL + "总失败项: " + str(fails))
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
