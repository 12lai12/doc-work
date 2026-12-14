# -*- coding: utf-8 -*-
r"""pptx_fill —— 按模板的版式/占位符填 PPT（不手画）。

为什么有它：上一轮 23 页稿子全用 Blank 版式 + 手画文本框（0 占位符 / 148 文本框 / 115 自选图形），
后果是改不动、换模板要重画、字号行高全靠自己算。这里的原则只有一条：
**模板有版式就填占位符；只有在没有图片占位符时才允许直接放图。**

内容包（JSON）：
{
  "size": "16:9",                        // 没有模板时用；16:9 / 4:3
  "title": "封面标题", "subtitle": "副标题",
  "slides": [
    {"kind": "section", "title": "第一部分"},
    {"kind": "content", "title": "要点", "bullets": ["第一点", "- 子项", "第二点"], "notes": "备注"},
    {"kind": "two",   "title": "对比", "left": ["A1","A2"], "right": ["B1","B2"]},
    {"kind": "image", "title": "示意图", "image": "D:/x.png", "caption": "图 1 说明"},
    {"kind": "table", "title": "数据", "table": [["列1","列2"],["a","b"]]}
  ]
}

用法：
  python pptx_fill.py CONTENT.json OUT.pptx [--template T.pptx] [--max-bullets 6] [--max-chars 260] [--dry-run]
退出码：0 成功；1 有页没填上（占位符不够）；2 用法/输入错。
"""
import sys, os, json

try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass

from pptx import Presentation
from pptx.util import Inches
from pptx.enum.shapes import PP_PLACEHOLDER

T = PP_PLACEHOLDER


def kind_of(layout):
    types = [ph.placeholder_format.type for ph in layout.placeholders]
    has = lambda t: t in types
    bodies = sum(1 for t in types if t in (T.BODY, T.OBJECT, T.TABLE, T.CHART, T.PICTURE))
    if has(T.CENTER_TITLE) or (has(T.TITLE) and has(T.SUBTITLE) and bodies == 0):
        return 'title'
    if has(T.TITLE) and bodies >= 2:
        return 'two'
    if has(T.TITLE) and has(T.PICTURE):
        return 'image'
    if has(T.TITLE) and bodies >= 1:
        return 'content'
    if has(T.TITLE):
        return 'titleonly'
    return 'other'


def pick_layout(prs, want, prefer_name=None):
    """按占位符签名挑版式；给了 prefer_name 就先按名字找（模板作者起的名字最准）。"""
    cands = [lay for m in prs.slide_masters for lay in m.slide_layouts]
    if prefer_name:
        for lay in cands:
            if prefer_name.lower() in lay.name.lower():
                return lay
    order = {'title': ['title'], 'section': ['title', 'other'], 'content': ['content', 'other'],
             'two': ['two', 'content', 'other'], 'image': ['image', 'content', 'other'],
             'table': ['content', 'other'], 'titleonly': ['titleonly', 'content', 'title']}
    for k in order.get(want, ['content', 'other']):
        for lay in cands:
            if kind_of(lay) == k:
                return lay
    return cands[0]


def placeholder(layout_slide, kinds):
    for ph in layout_slide.placeholders:
        try:
            t = ph.placeholder_format.type
        except Exception:
            continue
        if t in kinds:
            return ph
    return None


def drop_empty_placeholders(slide):
    """填完把没用上的占位符删掉——留着会显示"单击此处添加文本"，也会被判据记成空占位符。"""
    for ph in list(slide.placeholders):
        try:
            txt = (ph.text_frame.text or '').strip() if ph.has_text_frame else ''
        except Exception:
            txt = ''
        if not txt and ph.placeholder_format.type != T.PICTURE:
            el = ph._element
            el.getparent().remove(el)


def set_bullets(tf, items, base_level=0):
    tf.word_wrap = True
    first = True
    for raw in items:
        s = str(raw)
        lvl = base_level
        while s.startswith('  '):
            s = s[2:]
            lvl += 1
        if s.startswith('- ') or s.startswith('• '):
            s = s[2:]
            lvl += 1
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.text = s
        p.level = min(lvl, 4)


def split_bullets(items, max_bullets, max_chars):
    """太长就拆页：按条数与总字数双阈值，拆出来的页标题加（续）。"""
    pages, cur, n = [], [], 0
    for it in items:
        L = len(str(it))
        if cur and (len(cur) >= max_bullets or n + L > max_chars):
            pages.append(cur)
            cur, n = [], 0
        cur.append(it)
        n += L
    if cur:
        pages.append(cur)
    return pages or [[]]


def main(argv):
    if len(argv) < 3 or argv[1] in ('-h', '--help'):
        print(__doc__)
        return 0 if len(argv) > 2 else 2
    pack_p, out_p = argv[1], argv[2]
    for f in (pack_p,):
        if not os.path.exists(f):
            sys.stderr.write('找不到内容包: %s\n' % f)
            return 2
    tpl = argv[argv.index('--template') + 1] if '--template' in argv else None
    if tpl and not os.path.exists(tpl):
        sys.stderr.write('找不到模板: %s\n' % tpl)
        return 2
    max_bullets = int(argv[argv.index('--max-bullets') + 1]) if '--max-bullets' in argv else 6
    max_chars = int(argv[argv.index('--max-chars') + 1]) if '--max-chars' in argv else 260
    dry = '--dry-run' in argv

    pack = json.load(open(pack_p, encoding='utf-8'))
    prs = Presentation(tpl) if tpl else Presentation()
    if not tpl:
        size = str(pack.get('size', '16:9'))
        if size.replace(' ', '') == '4:3':
            prs.slide_width, prs.slide_height = Inches(10), Inches(7.5)
        else:
            prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)

    # 封面（模板自带首页版式就用它，不再手画）
    plan = []
    if pack.get('title'):
        plan.append({'kind': 'title', 'title': pack['title'], 'subtitle': pack.get('subtitle', '')})
    for s in pack.get('slides', []):
        kind = s.get('kind', 'content')
        if kind == 'content':
            for i, chunk in enumerate(split_bullets(s.get('bullets', []), max_bullets, max_chars)):
                plan.append(dict(s, kind='content', bullets=chunk,
                                 title=s.get('title', '') + ('' if i == 0 else '（续）')))
        else:
            plan.append(s)

    if dry:
        print('DRY-RUN 将生成 %d 页：' % len(plan))
        for i, p in enumerate(plan, 1):
            print('  %2d  %-8s %s' % (i, p.get('kind'), p.get('title', '')[:40]))
        return 0

    blank_slides = len(prs.slides)     # 模板里可能带着示例页，先记数量
    filled = empty = 0
    for item in plan:
        kind = item.get('kind', 'content')
        lay = pick_layout(prs, kind)
        slide = prs.slides.add_slide(lay)
        tph = placeholder(slide, (T.TITLE, T.CENTER_TITLE)) or placeholder(slide, (T.SUBTITLE,))
        if tph is not None and item.get('title'):
            tph.text_frame.text = str(item['title'])
            filled += 1
        body = placeholder(slide, (T.BODY, T.OBJECT))
        if kind == 'content' and body is not None:
            set_bullets(body.text_frame, item.get('bullets', []))
            filled += 1
        elif kind == 'two':
            left = placeholder(slide, (T.BODY, T.OBJECT))
            if left is not None:
                set_bullets(left.text_frame, item.get('left', []))
                filled += 1
            rights = [ph for ph in slide.placeholders if ph.placeholder_format.type in (T.BODY, T.OBJECT)]
            if len(rights) > 1:
                set_bullets(rights[1].text_frame, item.get('right', []))
                filled += 1
        elif kind == 'title' and item.get('subtitle'):
            sub = placeholder(slide, (T.SUBTITLE,))
            if sub is not None:
                sub.text_frame.text = str(item['subtitle'])
                filled += 1
        elif kind == 'table' and item.get('table'):
            rows = item['table']
            nr, nc = len(rows), len(rows[0])
            tbl_ph = None
            for ph in slide.placeholders:
                if ph.placeholder_format.type == T.TABLE:
                    tbl_ph = ph
                    break
            if tbl_ph is not None:
                tbl = tbl_ph.insert_table(rows=nr, cols=nc).table
            elif body is not None:
                # 没有表格占位符：在正文占位符的几何范围内放原生表格（不是截图），
                # 然后把空占位符删掉，免得"空占位符"判据报警
                tbl = slide.shapes.add_table(nr, nc, body.left, body.top, body.width, body.height).table
                body._element.getparent().remove(body._element)
            else:
                tbl = slide.shapes.add_table(nr, nc, Inches(0.8), Inches(1.8),
                                             prs.slide_width - Inches(1.6), Inches(4)).table
            for r, row in enumerate(rows):
                for c, val in enumerate(row):
                    tbl.cell(r, c).text = str(val)
            filled += 1
        elif kind == 'image' and item.get('image'):
            if os.path.exists(item['image']):
                pic_ph = placeholder(slide, (T.PICTURE,))
                if pic_ph is not None:
                    pic_ph.insert_picture(item['image'])
                else:
                    # 没有图片占位符才允许直接放图（唯一允许的“画”）
                    w = prs.slide_width
                    slide.shapes.add_picture(item['image'], int(w * 0.55), Inches(1.6),
                                             width=int(w * 0.40))
                filled += 1
            else:
                sys.stderr.write('图片不存在: %s\n' % item['image'])
                empty += 1
        if body is None and kind in ('content', 'two', 'table'):
            empty += 1
            sys.stderr.write('版式「%s」没有正文占位符，这一页没填上: %s\n' % (lay.name, item.get('title', '')))
        if item.get('notes') and slide.has_notes_slide:
            slide.notes_slide.notes_text_frame.text = str(item['notes'])
        drop_empty_placeholders(slide)

    prs.save(out_p)
    print('SLIDES=%d (模板原有 %d) 填充点=%d 未填=%d 版式=%s' % (
        len(prs.slides), blank_slides, filled, empty, json.dumps(
            sorted({s.slide_layout.name for s in prs.slides}), ensure_ascii=False)))
    print('OUT=' + os.path.abspath(out_p) + ' size=%dKB' % (os.path.getsize(out_p) // 1024))
    return 0 if empty == 0 else 1


if __name__ == '__main__':
    sys.exit(main(sys.argv))
