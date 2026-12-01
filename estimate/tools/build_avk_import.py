"""Build simple per-LK import files (Дефектний акт / ВОР) for AVK-5 from estimate/work/vor_*.csv.

Layout (one sheet, one header row):  № п/п | Шифр | Найменування робіт і витрат | Од. виміру | Кількість
Rows of type M/E follow their work position. 'МАТ' (new user resources) get an empty code.
Outputs to estimate/output/AVK_import/: NN_<lk>.xlsx, .xls (via LibreOffice), .csv (cp1251, ';', decimal comma), .txt (cp1251, tab).
"""
import csv
import glob
import os
import re
import subprocess

from openpyxl import Workbook
from openpyxl.styles import Font

from build_xlsx import ROOT, group, read_rows, num

OUT = os.path.join(ROOT, 'output', 'AVK_import')
HEADER = ['№ п/п', 'Шифр', 'Найменування робіт і витрат', 'Од. виміру', 'Кількість']


CP1251_FIX = str.maketrans({'Ø': 'д', 'ø': 'д', '⌀': 'д', '×': 'х', 'δ': 't=', '÷': '-', '≈': '~', '→': '->', '≤': '<=', '≥': '>=', '²': '2', '³': '3'})


def rows_for(lk_rows):
    out = []
    for i, r in enumerate(lk_rows, 1):
        code = r['code']
        if code.upper().startswith('МАТ'):
            code = ''
        out.append([i, code, r['name'].translate(CP1251_FIX), r['unit'].translate(CP1251_FIX), num(r['qty'])])
    return out


def fmt(q):
    return '' if q is None else ('%.6f' % q).rstrip('0').rstrip('.').replace('.', ',')


def safe(s):
    return re.sub(r'[^\w\-]+', '_', s, flags=re.U).strip('_')


def main():
    os.makedirs(OUT, exist_ok=True)
    for f in glob.glob(os.path.join(OUT, '*')):
        os.remove(f)
    lks = group(read_rows())
    for i, (lk, lk_rows) in enumerate(lks.items(), 1):
        base = os.path.join(OUT, f'{i:02d}_{safe(lk)}')
        data = rows_for(lk_rows)
        wb = Workbook()
        ws = wb.active
        ws.title = 'ВОР'
        ws.append(HEADER)
        for c in ws[1]:
            c.font = Font(bold=True)
        for r in data:
            ws.append(r)
        for col, w in zip('ABCDE', (7, 16, 80, 12, 12)):
            ws.column_dimensions[col].width = w
        wb.save(base + '.xlsx')
        for ext, delim in (('.csv', ';'), ('.txt', '\t')):
            with open(base + ext, 'w', encoding='cp1251', errors='strict', newline='') as fh:
                w = csv.writer(fh, delimiter=delim, lineterminator='\r\n')
                w.writerow(HEADER)
                for r in data:
                    w.writerow([r[0], r[1], r[2].replace('\n', ' '), r[3], fmt(r[4])])
        print(f'{len(data):4d}  {os.path.basename(base)}')
    subprocess.run(['soffice', '--headless', '--convert-to', 'xls', '--outdir', OUT]
                   + sorted(glob.glob(os.path.join(OUT, '*.xlsx'))),
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


if __name__ == '__main__':
    main()
