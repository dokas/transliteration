"""Import package for one local estimate: AVK text file(s) + list of resources to add manually with 1093 prices.

Usage: python3 build_lk_package.py <lk name> <out subdir> <file prefix>
e.g.   python3 build_lk_package.py "водопостачання та водовідведення" VK 04_VK
Requires build_avk_txt.py to have been run (output/AVK_txt, output/AVK_txt_NDI_1093).
"""
import glob
import os
import shutil
import sys

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font

from build_validation import load_pvr, match
from build_avk_import import safe as safe_name
from build_xlsx import ROOT, num


def main(lk, sub, prefix):
    out = os.path.join(ROOT, 'output', sub)
    os.makedirs(out, exist_ok=True)
    fname = None
    for variant, suffix in (('AVK_txt', ''), ('AVK_txt_NDI_1093', '_z_NDI_1093')):
        for f in glob.glob(os.path.join(ROOT, 'output', variant, '*.txt')):
            if os.path.basename(f)[3:-4] == safe_name(lk):
                shutil.copy(f, os.path.join(out, f'{prefix}{suffix}.txt'))
                fname = os.path.basename(f)
    if not fname:
        sys.exit(f'no txt for {lk}')
    pvr = load_pvr()
    by_code = {}
    for p in pvr:
        by_code.setdefault(p['code'], []).append(p)
    src = openpyxl.load_workbook(os.path.join(ROOT, 'output', 'AVK_txt', '00_resursy_bez_shyfru.xlsx')).active
    rows = [r for r in src.iter_rows(min_row=2, values_only=True) if r[0] == lk]
    wb = Workbook()
    ws = wb.active
    ws.title = 'Внести вручну'
    ws.append(['№', 'Вставити після позиції (шифр)', 'Тип', 'Шифр у 1093', 'Найменування', 'Од.', 'Кількість',
               'Ціна 1093, грн/од', 'Варіант 1093', 'Назва в 1093', 'Обґрунтування ціни 1093'])
    for c in ws[1]:
        c.font = Font(bold=True)
    priced = 0
    for i, r in enumerate(rows, 1):
        p, how = match({'code': r[4] or 'МАТ', 'name': r[5], 'type': r[3] or 'M'}, pvr, by_code)
        priced += bool(p)
        ws.append([i, r[2], r[3], r[4], r[5], r[6], r[7], num(p['price']) if p else None, p['variant'] if p else '',
                   f"{p['name']} [{how}]" if p else '', p['source'] if p else ''])
    for col, w in zip('ABCDEFGHIJK', (4, 18, 5, 18, 60, 8, 10, 12, 8, 50, 40)):
        ws.column_dimensions[col].width = w
    wb.save(os.path.join(out, f'{prefix}_resursy_vruchnu.xlsx'))
    print(f'{lk}: manual rows {len(rows)}, with 1093 price {priced}')


if __name__ == '__main__':
    main(*sys.argv[1:4])
