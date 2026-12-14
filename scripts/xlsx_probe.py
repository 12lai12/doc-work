# -*- coding: utf-8 -*-
r"""xlsx_probe —— Excel 的结构清单（不开 Excel、不渲图）。

盘点：工作表/尺寸/合并/公式/错误值/图表/图片/定义名称/列宽/冻结窗格/数据校验/表格对象。
判据口径见 references/formats/xlsx.md。

用法：python xlsx_probe.py IN.xlsx [-o spec.json] [--detail]
"""
import sys, os, json, collections

try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass

import openpyxl
from openpyxl.utils import get_column_letter

ERR_TOKENS = ('#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#N/A', '#NULL!', '#NUM!', '#SPILL!', '#CALC!')


def spec_of(path, detail=False):
    wbf = openpyxl.load_workbook(path, data_only=False)
    wbv = openpyxl.load_workbook(path, data_only=True)
    out = {"file": os.path.basename(path), "sheets": [], "defined_names": [],
           "charts": 0, "images": 0, "formulas": 0, "errors": [], "uncached": [],
           "numeric_text": 0, "merged": 0, "cells": 0}
    try:
        out["defined_names"] = [n for n in wbf.defined_names]
    except Exception:
        pass
    for ws in wbf.worksheets:
        wsv = wbv[ws.title] if ws.title in wbv.sheetnames else None
        dims = ws.dimensions
        nonempty = 0
        formulas = errors = 0
        numeric_text = 0
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                nonempty += 1
                if isinstance(c.value, str) and c.value.startswith('='):
                    formulas += 1
                    cv = wsv[c.coordinate].value if wsv is not None else None
                    if cv is None:
                        out["uncached"].append("%s!%s" % (ws.title, c.coordinate))
                    elif isinstance(cv, str) and cv.strip() in ERR_TOKENS:
                        errors += 1
                        out["errors"].append("%s!%s=%s" % (ws.title, c.coordinate, cv))
                elif isinstance(c.value, str) and not c.value.startswith('='):
                    if c.value in ERR_TOKENS:
                        errors += 1
                        out["errors"].append("%s!%s=%s" % (ws.title, c.coordinate, c.value))
                    s = c.value.strip().replace(',', '')
                    if s and (s.replace('.', '', 1).isdigit() or (s.startswith('-') and s[1:].replace('.', '', 1).isdigit())):
                        numeric_text += 1
        widths = {}
        for k, d in (ws.column_dimensions or {}).items():
            if d and d.width:
                widths[k] = round(d.width, 1)
        merged = len(ws.merged_cells.ranges)
        charts = len(getattr(ws, '_charts', []) or [])
        images = len(getattr(ws, '_images', []) or [])
        out["formulas"] += formulas
        out["errors"].extend([])
        out["numeric_text"] += numeric_text
        out["merged"] += merged
        out["charts"] += charts
        out["images"] += images
        out["cells"] += nonempty
        out["sheets"].append({
            "name": ws.title, "dims": dims, "nonempty": nonempty,
            "formulas": formulas, "errors": errors, "numeric_text": numeric_text,
            "merged": merged, "charts": charts, "images": images,
            "col_widths": dict(list(widths.items())[:20]) if detail else len(widths),
            "freeze": str(ws.freeze_panes) if ws.freeze_panes else None,
            "print_area": str(ws.print_area) if ws.print_area else None,
            "orientation": ws.page_setup.orientation,
            "paper": ws.page_setup.paperSize,
            "row_range": [ws.max_row, ws.max_column],
        })
    return out


def main(argv):
    if len(argv) < 2 or argv[1] in ('-h', '--help'):
        print(__doc__)
        return 0 if len(argv) > 1 else 2
    src = argv[1]
    if not os.path.exists(src):
        sys.stderr.write('找不到文件: %s\n' % src)
        return 2
    if not src.lower().endswith(('.xlsx', '.xlsm')):
        sys.stderr.write('xlsx_probe 要的是 .xlsx/.xlsm（.xls 先用 Excel 另存为 .xlsx）\n')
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
    print('SHEETS=%d CELLS=%d FORMULAS=%d ERRORS=%d UNCACHED=%d NUMTEXT=%d MERGED=%d CHARTS=%d IMAGES=%d' % (
        len(spec['sheets']), spec['cells'], spec['formulas'], len(spec['errors']),
        len(spec['uncached']), spec['numeric_text'], spec['merged'], spec['charts'], spec['images']))
    for s in spec['sheets']:
        print('  - %s  dims=%s  cells=%d formulas=%d errors=%d merged=%d charts=%d' % (
            s['name'], s['dims'], s['nonempty'], s['formulas'], s['errors'], s['merged'], s['charts']))
    if '-o' not in argv:
        print(js)
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv))
