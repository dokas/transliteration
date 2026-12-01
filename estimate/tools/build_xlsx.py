"""Assemble per-discipline VOR CSV files into Excel workbooks for import into AVK-5.

Input:  estimate/work/vor_*.csv  (lk;razdil;type;code;name;unit;qty;formula;source;old_qty;note)
Output: estimate/output/VOR_ZMBP-26-161.xlsx        - one sheet per local estimate (LK), import layout
        estimate/output/Porivniannia_z_1093.xlsx     - comparison with previous estimate 1093.imd
"""
import csv
import glob
import os
import re
import sys
from collections import OrderedDict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WORK = os.path.join(ROOT, 'work')
OUT = os.path.join(ROOT, 'output')

LK_ORDER = [
    'демонтажні роботи', 'конструктивні рішення', 'конструкції металеві', 'архітектурні рішення',
    'водопостачання та водовідведення', 'опалення', 'вентиляція', 'електротехнічні рішення',
    'устаткування електротехнічних рішень', 'пожежна безпека', 'устаткування пожежної безпеки',
    'пнр, пожежна безпека', 'захист від блискавки', 'благоустрій',
]
LK_ALIAS = {'устаткування етр': 'устаткування електротехнічних рішень'}
FIELDS = ['lk', 'razdil', 'type', 'code', 'name', 'unit', 'qty', 'formula', 'source', 'old_qty', 'note']
HEAD = Font(bold=True)
SEC = PatternFill('solid', fgColor='DDEBF7')
WARN = PatternFill('solid', fgColor='FFF2CC')


def num(v):
    v = (v or '').strip().replace(' ', '').replace(',', '.')
    try:
        return float(v)
    except ValueError:
        return None


def read_rows():
    rows = []
    for path in sorted(glob.glob(os.path.join(WORK, 'vor_*.csv'))):
        with open(path, encoding='utf-8-sig', newline='') as f:
            for r in csv.DictReader(f, delimiter=';'):
                r = {k: (r.get(k) or '').strip() for k in FIELDS}
                if not r['code'] and not r['name']:
                    continue
                lk = r['lk'].lower() or os.path.basename(path)
                r['lk'] = LK_ALIAS.get(lk, lk)
                r['_file'] = os.path.basename(path)
                rows.append(r)
    return rows


def group(rows):
    lks = OrderedDict()
    for name in LK_ORDER:
        lks[name] = []
    for r in rows:
        lks.setdefault(r['lk'], []).append(r)
    return OrderedDict((k, v) for k, v in lks.items() if v)


def sheet_title(i, lk):
    t = re.sub(r'[\[\]\*\?/\\:]', ' ', f'{i:02d} {lk}')
    return t[:31]


def autosize(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def build_vor(lks, path):
    wb = Workbook()
    wb.remove(wb.active)
    summary = wb.create_sheet('Зміст')
    summary.append(['№ ЛК', 'Локальний кошторис', 'Робіт (W)', 'Матеріалів (M)', 'Устаткування (E)', 'Потребує перевірки'])
    for c in summary[1]:
        c.font = HEAD
    for i, (lk, rows) in enumerate(lks.items(), 1):
        ws = wb.create_sheet(sheet_title(i, lk))
        ws.append([f'Відомість обсягів робіт. Локальний кошторис № 02-01-{i:02d}: {lk}'])
        ws['A1'].font = Font(bold=True, size=12)
        ws.append(['Об\'єкт: Реконструкція будівлі гаража (літ. Д-1) та корпусу № 3 (літ. «Г-3») під адмінбудівлю корпус № 4, '
                   'вул. Відінська, 4, 4-Б, м. Рівне. РП ЗМБП-26-161'])
        ws.append([])
        ws.append(['№ п/п', 'Шифр', 'Найменування робіт і витрат', 'Од. виміру', 'Кількість', 'Тип', 'Формула', 'Джерело', 'Було (1093)', 'Примітка'])
        for c in ws[4]:
            c.font = HEAD
            c.alignment = Alignment(wrap_text=True, vertical='center')
        n, cur_sec, cnt, warn = 0, None, {'W': 0, 'M': 0, 'E': 0}, 0
        for r in rows:
            if r['razdil'] and r['razdil'] != cur_sec:
                cur_sec = r['razdil']
                ws.append(['', '', f'Розділ. {cur_sec}'])
                for c in ws[ws.max_row]:
                    c.fill = SEC
                    c.font = HEAD
            t = (r['type'] or 'W').upper()[:1]
            cnt[t] = cnt.get(t, 0) + 1
            n += 1
            ws.append([n, r['code'], r['name'], r['unit'], num(r['qty']), t, r['formula'], r['source'], num(r['old_qty']), r['note']])
            if 'low' in r['note'].lower() or num(r['qty']) is None or r['code'].upper().startswith('МАТ') and t == 'W':
                warn += 1
                for c in ws[ws.max_row]:
                    c.fill = WARN
            ws.cell(ws.max_row, 3).alignment = Alignment(wrap_text=True, vertical='top')
            ws.cell(ws.max_row, 5).number_format = '0.#####'
        autosize(ws, [6, 16, 70, 12, 12, 5, 28, 18, 12, 40])
        ws.freeze_panes = 'A5'
        summary.append([f'02-01-{i:02d}', lk, cnt.get('W', 0), cnt.get('M', 0), cnt.get('E', 0), warn])
    autosize(summary, [10, 42, 10, 14, 16, 18])
    wb.save(path)


def build_compare(lks, path):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Порівняння'
    ws.append(['ЛК', 'Шифр', 'Найменування', 'Од.', 'ЗМБП-26-161', 'Було 1093 (ЗМБП-25-150)', 'Різниця', 'Статус'])
    for c in ws[1]:
        c.font = HEAD
    for lk, rows in lks.items():
        for r in rows:
            q, o = num(r['qty']), num(r['old_qty'])
            if o is None:
                st = 'нова'
            elif q is None:
                st = '?'
            elif abs(q - o) <= 1e-6 * max(1, abs(o)):
                st = 'без змін'
            else:
                st = 'змінено'
            ws.append([lk, r['code'], r['name'], r['unit'], q, o, (q - o) if q is not None and o is not None else None, st])
    autosize(ws, [30, 16, 70, 10, 14, 18, 12, 10])
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


def main():
    rows = read_rows()
    if not rows:
        sys.exit('no vor_*.csv found')
    os.makedirs(OUT, exist_ok=True)
    lks = group(rows)
    build_vor(lks, os.path.join(OUT, 'VOR_ZMBP-26-161.xlsx'))
    build_compare(lks, os.path.join(OUT, 'Porivniannia_z_1093.xlsx'))
    for lk, r in lks.items():
        print(f'{len(r):4d}  {lk}')


if __name__ == '__main__':
    main()
