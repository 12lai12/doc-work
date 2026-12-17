# -*- coding: utf-8 -*-
"""按变更包逐段替换 docx 里的文字（保留原 run 格式）。不重建结构——整册重排见 SKILL.md 路由表「整册重建」一行。

用法：
  python fill_docx.py IN.docx VALUES.json OUT.docx [--dry-run]           # 单值表：{token: 文本}
  python fill_docx.py IN.docx PACKS.json  OUT.docx --packs [--dry-run]   # 变更包：按段落索引/前缀落盘
注意：--packs 是**开关**，位置在最后；参数顺序固定为 IN / JSON / OUT。
"""
import sys, re, json, copy
import lxml.etree as ET
from docx import Document
from docx.oxml.ns import qn

NL = chr(10)
# \w 在 py3 里含中日韩汉字，所以中文占位符名同样认（外部评测 P2-2：旧写法只限 ASCII，
# 模板写 {{姓名}} 时改动数报 0、退码 0，产物里占位符原样留着——静默空转）。
TOKEN = r"[{][{](\w+)[}][}]"


def rpr_sig(run):
    rp = run._element.find(qn("w:rPr"))
    return "" if rp is None else ET.tostring(rp)


def merge_runs(p):
    runs = p.runs
    i = 0
    while i < len(runs) - 1:
        cur, nxt = runs[i], runs[i + 1]
        if rpr_sig(cur) == rpr_sig(nxt):
            cur.text = (cur.text or "") + (nxt.text or "")
            nxt._element.getparent().remove(nxt._element)
            runs = p.runs
        else:
            i += 1


def set_para_text(p, new):
    merge_runs(p)
    if not p.runs:
        p.add_run(new)
        return
    p.runs[0].text = new
    for r in p.runs[1:]:
        r.text = ""


def iter_paragraphs(document):
    for p in document.paragraphs:
        yield p
    for t in document.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    yield p
    for s in document.sections:
        for hf in (s.header, s.footer):
            for p in hf.paragraphs:
                yield p
            for t in hf.tables:
                for row in t.rows:
                    for c in row.cells:
                        for p in c.paragraphs:
                            yield p


def all_text(path):
    """全文档 w:t 扫描：文本框、脚注、尾注、批注都算，别只扫 d.paragraphs。"""
    import zipfile
    z = zipfile.ZipFile(path)
    out = []
    for nm in z.namelist():
        if not (nm.startswith("word/") and nm.endswith(".xml")):
            continue
        root = ET.fromstring(z.read(nm))
        for t in root.iter():
            if t.tag.endswith("}t") and t.text:
                out.append(t.text)
    return "".join(out)


def leftover_tokens(path):
    return sorted(set(re.findall(TOKEN, all_text(path))))


def fill_tokens(doc, mapping, report):
    n = 0
    for p in iter_paragraphs(doc):
        if "{{" not in p.text:
            continue
        merge_runs(p)
        hits = re.findall(TOKEN, p.text)
        if not hits:
            if '{{' in p.text or '}}' in p.text:
                # 形态像占位符却没被判据认下（含空格、全角括号、跨 run 拆断等）：出声并报计数，
                # 与本技能「零静默计数」原则一致（外部评测 P2-2）
                report.append(("token", "未识别占位形态", p.text.strip()[:40]))
            continue
        new = re.sub(TOKEN, lambda mm: str(mapping[mm.group(1)]) if mm.group(1) in mapping else mm.group(0), p.text)
        if new == p.text:
            report.append(("token", "缺值", ",".join(hits)))
            continue
        set_para_text(p, new)
        n += 1
    return n


def apply_packs(doc, packs, report):
    paras = list(doc.paragraphs)
    n = 0
    def _pk(p):
        v = p.get("para") if isinstance(p, dict) else None
        s = str(v) if v is not None else "0"
        return -int(s) if s.lstrip("-").isdigit() else 0
    for pk in sorted(packs, key=_pk):     # 降序：删段不会打乱前面索引
        if not isinstance(pk, dict) or "para" not in pk:
            # 外部评测 P2-2：[{find,replace}] 这类缺 para 键的条目以前在 int(pk["para"]) 上抛裸 KeyError
            report.append(("pack", "缺 para 键", str(pk)[:40]))
            continue
        try:
            i = int(pk["para"])
        except (TypeError, ValueError):
            # 第 10 份外部评测 F3：para 填成标题文本（如 '内容提要'）曾在 int() 上抛裸
            # ValueError traceback——P2-2 收了缺键，没收非数值。现记 report 判红，不裸栈。
            report.append(("pack", "para 非数值", str(pk.get("para"))[:40]))
            continue
        if i < 0 or i >= len(paras):
            # 负数索引会悄悄命中段落尾部（paras[-1]＝最后一篇），比越界更隐蔽，一并挡
            report.append(("pack", "越界", str(i)))
            continue
        p = paras[i]
        mode = pk.get("mode", "frag")
        if mode not in ("delete", "full", "insert_after", "frag"):
            # 第 10 份外部评测 F3：未知 mode（如 'replace'）曾静默落到默认 frag 分支执行，
            # 用户以为换了整段、实际做的是子串替换——违背「不许静默假绿」，现点名判红。
            report.append(("pack", "未知 mode", mode[:40]))
            continue
        old, new = pk.get("old", ""), pk.get("new", "")
        if mode == "delete":
            report.append(("pack", "delete", str(i) + ":" + p.text[:40]))
            p._p.getparent().remove(p._p)
            n += 1
            continue
        if mode == "full":
            if old and old not in p.text:
                report.append(("pack", "片段不存在", str(i) + ":" + old[:30]))
                continue
            report.append(("pack", "full", str(i) + ":" + p.text[:30] + " -> " + new[:30]))
            set_para_text(p, new)
            n += 1
            continue
        if mode == "insert_after":
            np = copy.deepcopy(p._p)
            p._p.addnext(np)
            from docx.text.paragraph import Paragraph
            q = Paragraph(np, p._parent)
            set_para_text(q, new)
            report.append(("pack", "insert_after", str(i) + ":+1 段"))
            paras = list(doc.paragraphs)
            n += 1
            continue
        if old == "":
            # 第 10 份外部评测 F3：frag 的空 old 是合法子串（"" in text 恒真），str.replace("")
            # 会把新文本插进每个字符之间——产物已废，旧码却报「APPLY 改动 1 处」退 0。
            # 整段替换请写 mode:"full"；frag 的 old 必须非空。
            report.append(("pack", "frag 空 old", str(i) + ":" + new[:24]))
            continue
        if old not in p.text:
            report.append(("pack", "片段不存在", str(i) + ":" + old[:30]))
            continue
        set_para_text(p, p.text.replace(old, new))
        report.append(("pack", "frag", str(i) + ":" + old[:24] + " -> " + new[:24]))
        n += 1
    return n


def main(argv):
    FLAGS = ("--dry-run", "--packs")
    if argv[1:2] and argv[1] in ('-h', '--help'):
        # 历史里 --help 以退码 2 收场（被猜错过两次），当失败信号误导换路
        sys.stdout.write(__doc__)
        return 0
    args = [a for a in argv[1:] if a not in FLAGS]      # 两个开关都不算位置参数
    dry = "--dry-run" in argv
    if len(args) != 3:
        sys.stderr.write("usage: python fill_docx.py IN.docx VALUES.json OUT.docx [--dry-run]" + NL)
        sys.stderr.write("       python fill_docx.py IN.docx PACKS.json OUT.docx --packs [--dry-run]" + NL)
        return 2
    src, val, out = args
    packs = "--packs" in argv
    doc = Document(src)
    data = json.load(open(val, encoding="utf-8"))
    report = []
    if packs:
        # 外部评测 P2-2：把 token 映射表（最容易传错的形态）当 packs 传，以前经 data.get("packs", [])
        # 静默变空表——「APPLY 改动 0 处 + OK」的假绿，正是本技能定义要根除的形态错。
        if isinstance(data, list):
            _pl = data
        elif isinstance(data, dict) and isinstance(data.get("packs"), list):
            _pl = data["packs"]
        else:
            sys.stderr.write("PACKS 形态不符：--packs 要的是 [{para,mode,old,new}, …] 数组或含 packs 数组的对象，"
                             "实际是 %s。若这是 {{token}}:值 映射表，去掉 --packs 走 token 模式。" % type(data).__name__ + NL)
            return 2
        if not _pl:
            print("WARN packs 为空：形态对但没有一条指令，本次 0 改动（若非预期，检查生成端）")
        n = apply_packs(doc, _pl, report)
    else:
        if not isinstance(data, dict):
            sys.stderr.write("VALUES 形态不符：token 模式要的是 {占位符: 值} 对象，实际是 %s（变更包请加 --packs）" % type(data).__name__ + NL)
            return 2
        n = fill_tokens(doc, data, report)
    _unk = [r for r in report if r[1] == '未识别占位形态']
    if _unk:
        print("WARN 未识别占位形态 %d 处（形态像 {{...}} 却没被认成 token，多半含空格或全角符号——改名或去掉空格，别当没看见）" % len(_unk))
    print(("DRY-RUN " if dry else "APPLY ") + "改动 " + str(n) + " 处")
    for r in report:
        print("  " + r[0] + " | " + r[1] + " | " + r[2])
    if dry:
        print("（未写文件）")
        return 0
    if out == src:
        sys.stderr.write("拒绝覆盖输入文件，请给新文件名" + NL)
        return 3
    doc.save(out)
    txt = all_text(out)
    bad = []
    if not packs:
        left = leftover_tokens(out)
        if left:
            bad.append("剩余 token: " + repr(left))
    else:
        _n_pk = sum(1 for r in report if r[1] == "缺 para 键")
        if _n_pk:
            bad.append("packs 缺 para 键: %d 条（见 report 行，不算干净交付）" % _n_pk)
        # 第 10 份外部评测 F3：形态违规逐类点名并入 FAIL 判定——未知 mode / frag 空 old /
        # para 非数值 / 越界。这些 pack 未执行，新片段自然不见，光靠「新片段未见」会把
        # 根因埋成二次症状，必须先报根因。
        for _tag in ("未知 mode", "frag 空 old", "para 非数值", "越界"):
            _n = sum(1 for r in report if r[1] == _tag)
            if _n:
                bad.append("packs %s: %d 条（该 pack 未执行，见 report 行）" % (_tag, _n))
        for pk in (data if isinstance(data, list) else (data.get("packs") or [])):
            if not isinstance(pk, dict):
                continue
            if pk.get("mode") == "delete":
                continue
            probe = (pk.get("new") or "")[:24]
            if probe and probe not in txt:
                bad.append("新片段未见: para=" + str(pk.get("para")) + " " + probe)
    if bad:
        sys.stderr.write(NL.join(bad) + NL)
        return 1
    print("OK -> " + out)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
