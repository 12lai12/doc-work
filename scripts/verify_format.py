# -*- coding: utf-8 -*-
"""按「期望值表」断言一份 docx 的规格（通用，不含任何具体文档的内容假设）。

用法：python verify_format.py 实测spec.json [期望expect.json]
  实测 spec 由 collect_spec.py 产出；期望表缺省时只跑与内容无关的不变式。
  expect.json 形如 {"body.size": 12.0, "toc.entries": 13, "images": 8, "hanzi_body": [3000, 4000]}
  键用点号下钻 spec；值是数字/字符串则要求相等；[下限, 上限] 两元组按区间判。
"""
import sys, json
try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass      # 被别的脚本 import 或 stdout 被接管时不能再配置，忽略即可

INVARIANTS = [
    ('标题缺 outlineLvl 处=0', 'outline_missing', 0),
    ('pPr 定序违规=0', 'ppr_order_bad', 0),
    ('混合括号=0', 'counts.mixed_paren', 0),
    ('双标点=0', 'counts.double_punct', 0),
    ('图注未被正文引用=0', 'figures.uncited', 0),
    ('未识别图注/文本框=0', 'unrecognized.count', 0),   # 零静默：不认识的形态必须计数，非 0 即红
    ('表格溢出版心 张=0', 'layout.tbl_over', 0),        # XML 全绿仍歪：tblInd+gridCol 必须 ≤ 版心
    ('首行缩进疑似多乘100 处=0', 'layout.firstline_over', 0),  # firstLineChars 单位是百分之一字符
]


def dig(spec, path):
    cur = spec
    for part in path.split('.'):
        if isinstance(cur, dict) and part in cur:
            cur = cur[part]
        else:
            return None
    return cur


def main():
    spec = json.load(open(sys.argv[1], encoding='utf-8'))
    expect = json.load(open(sys.argv[2], encoding='utf-8')) if len(sys.argv) > 2 else {}
    bad = 0
    for name, path, want in INVARIANTS:
        got = dig(spec, path)
        n = len(got) if isinstance(got, list) else got
        ok = (n == want)
        bad += (0 if ok else 1)
        print(('PASS' if ok else 'FAIL'), name, '| 期望', want, '| 实得', n)
    pfp = dig(spec, 'page_field_parts') or []
    split_ok = bool(dig(spec, 'page_split_ok'))
    if len(pfp) > 1 and not split_ok:
        bad += 1
        print('FAIL PAGE 域落在多个部件', '| 实得', pfp)
    elif len(pfp) > 1:
        print('NOTE PAGE 域在多个页脚部件（有首页不同/奇偶页不同，属正常）', '|', pfp)
    elif len(pfp) == 0:
        print('NOTE 全文档没有 PAGE 域（无页码；要页码就补页脚域；扫描面=word/ 全部部件，instrText 与 fldSimple 都认）')
    else:
        print('PASS PAGE 域只在一个部件', '| 实得', pfp)
    conflicts = dig(spec, 'layout.ind_conflict') or []
    if conflicts:
        print('NOTE 缩进声明不一致 %d 处（同段 firstLine 与 firstLineChars 换算后不等，Word 以字符值为准）' % len(conflicts))
    big = dig(spec, 'layout.firstline_big')
    if big:
        print('NOTE 大缩进段落 %s 处（4~20 字符，可能是封面排版手法，确认即可）' % big)
    cov = dig(spec, 'cover') or {}
    if cov.get('detected'):
        labels = cov.get('fields_found') or []
        print('NOTE 封面字段（自动识别的「标签：」）', '|', labels)
        ok2 = cov.get('line_style') in ('border', 'underline')
        bad += (0 if ok2 else 1)
        print(('PASS' if ok2 else 'FAIL'), '封面填空线已实现（border/underline）', '| 实得', cov.get('line_style'))
        print('NOTE 封面线的"端点对齐"XML 判不了：须渲第 1 页跑 layout_probe.py 的 hlines')
    else:
        print('NOTE 未检测到封面结构（前 60 段没有「标签：」形态）——无封面或封面是纯图片/文本框')
    for path, want in expect.items():
        got = dig(spec, path)
        if isinstance(want, list) and len(want) == 2:
            ok = got is not None and want[0] <= got <= want[1]
            shown = '%s~%s' % tuple(want)
        else:
            n = len(got) if isinstance(got, list) else got
            ok = (n == want)
            shown = want
        bad += (0 if ok else 1)
        print(('PASS' if ok else 'FAIL'), path, '| 期望', shown, '| 实得', got)
    print('---- FAIL 合计', bad)
    sys.exit(0 if bad == 0 else 1)


if __name__ == '__main__':
    main()