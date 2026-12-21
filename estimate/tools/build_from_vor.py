"""Build AVK import files from a VOR CSV (one or many local estimates).

VOR CSV (UTF-8, ';'): [lk;]section;n;type;code;qty;unit;ndi_name;work_name;formula;basis;confidence;note
  type S = section, P = work with NDI code (qty in NDI unit), M = resource without code, K = comment.
Output into <out_dir>:
  <prefix>_<lk>.xls/.xlsx  — AVK Excel import (Shift+M, answer «Ні»): :Л, S, К, П rows; quantity as text with decimal comma
  <prefix>_resursy_bez_shyfru.xlsx — resources without code (enter manually or via price base), with price and source
  <prefix>_perevirka.xlsx — all rows with NDI name check and confidence, for the estimator
Every P code is checked against the NDI dump; a missing code stops the build.
Usage: python3 build_from_vor.py <vor.csv> <ndi_all.csv> <out_dir> <prefix> [default_lk]
"""
import csv
import os
import re
import subprocess
import sys
from collections import OrderedDict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


def num(x):
    s = str(x or '').replace(' ', '').replace('\u00a0', '').replace('.', ',')
    return s


def fnum(x):
    try:
        return float(str(x).replace(' ', '').replace('\u00a0', '').replace(',', '.'))
    except ValueError:
        return None


def ndi_names(path):
    names = {}
    for r in csv.DictReader(open(path, encoding='utf-8'), delimiter=';'):
        if r['code'] not in names or not r['old_code']:
            names[r['code']] = (r['name'], r['unit'])
    return names


def price_of(basis):
    m = re.search(r'ціна\s*([\d\s\u00a0]+(?:[.,]\d+)?)', basis or '')
    return fnum(m.group(1)) if m else None


def save_xls(wb, path):
    wb.save(path + '.xlsx')
    subprocess.run(['soffice', '--headless', '--convert-to', 'xls', '--outdir', os.path.dirname(path) or '.', path + '.xlsx'],
                   check=True, capture_output=True)


def main(vor, ndi, out, prefix, default_lk=''):
    os.makedirs(out, exist_ok=True)
    names = ndi_names(ndi)
    rows = list(csv.DictReader(open(vor, encoding='utf-8-sig'), delimiter=';'))
    missing = [r['code'] for r in rows if r['type'] == 'P' and r['code'] not in names]
    if missing:
        sys.exit('Немає в НДІ: ' + ', '.join(missing))
    by_lk = OrderedDict()
    for r in rows:
        by_lk.setdefault(r.get('lk') or default_lk, []).append(r)
    res = Workbook()
    rs = res.active
    rs.title = 'Ресурси без шифру'
    rs.append(['ЛК', 'Розділ', '№', 'Найменування', 'Од.', 'К-сть', 'Ціна без ПДВ, грн', 'Сума, грн', 'Джерело ціни', 'Примітка'])
    chk = Workbook()
    cs = chk.active
    cs.title = 'Перевірка'
    cs.append(['ЛК', 'Розділ', '№', 'Тип', 'Шифр', 'Робота (ВОР)', 'Назва в НДІ', 'Од. НДІ', 'К-сть', 'Од.', 'Як пораховано',
               'Обґрунтування', 'Впевненість', 'Примітка'])
    fills = {'висока': 'C6EFCE', 'середня': 'FFEB9C', 'низька': 'FFC7CE'}
    for lk, lrows in by_lk.items():
        wb = Workbook()
        ws = wb.active
        ws.append([':Л'])
        sec = ''
        for r in lrows:
            t = r['type']
            if t == 'S':
                sec = r['work_name']
                ws.append(['S', sec])
            elif t == 'K':
                ws.append(['К', r['work_name']])
            elif t == 'P':
                ws.append(['П', r['code'], num(r['qty']), '', '', '', '', '', '', (r.get('note') or '')[:250]])
            elif t == 'M':
                p, q = price_of(r['basis']), fnum(r['qty'])
                rs.append([lk, sec, r['n'], r['work_name'], r['unit'], q, p, round(p * q, 2) if p and q else None,
                           r['basis'], r.get('note')])
            if t in 'PM':
                nm, un = names.get(r['code'], ('', '')) if t == 'P' else ('', '')
                cs.append([lk, sec, r['n'], t, r['code'], r['work_name'], nm, un, fnum(r['qty']), r['unit'], r['formula'],
                           r['basis'], r['confidence'], r.get('note')])
                c = fills.get((r['confidence'] or '').strip())
                if c:
                    cs.cell(cs.max_row, 13).fill = PatternFill('solid', fgColor=c)
        for row in ws.iter_rows(min_col=2, max_col=3):
            for c in row:
                c.number_format = '@'
        save_xls(wb, os.path.join(out, f'{prefix}_{lk}' if lk else prefix))
        print(lk, sum(1 for r in lrows if r['type'] == 'P'), 'works,', sum(1 for r in lrows if r['type'] == 'M'), 'resources')
    for w, widths in ((rs, [8, 25, 5, 60, 8, 10, 12, 12, 40, 40]), (cs, [8, 25, 5, 5, 12, 55, 55, 10, 10, 8, 40, 30, 11, 40])):
        for i, wd in enumerate(widths, 1):
            w.column_dimensions[w.cell(1, i).column_letter].width = wd
        for c in w[1]:
            c.font = Font(bold=True)
        w.freeze_panes = 'A2'
    res.save(os.path.join(out, f'{prefix}_resursy_bez_shyfru.xlsx'))
    chk.save(os.path.join(out, f'{prefix}_perevirka.xlsx'))


if __name__ == '__main__':
    main(*sys.argv[1:6])
