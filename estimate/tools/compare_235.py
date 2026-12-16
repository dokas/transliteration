"""Compare our VOR (work/vor_*.csv) with the estimator's final estimate 235 (work/lk_235.csv from parse_lk_print.py).

Output: output/Porivniannia_z_235.xlsx
Matching inside a group of LKs: 1) same standard code, closest quantity; 2) name similarity >= 0.6 (any code).
"""
import csv
import difflib
import os
import re
from collections import OrderedDict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from build_xlsx import ROOT, num, read_rows

GROUPS = OrderedDict([
    ('Будівельна частина', (('демонтажні роботи', 'конструктивні рішення', 'конструкції металеві', 'архітектурні рішення'),
                            ('02-01-01', '02-01-02', '02-01-03', '02-01-04'))),
    ('Водопостачання', (('водопостачання та водовідведення',), ('02-01-05',))),
    ('Опалення', (('опалення',), ('02-01-06',))),
    ('Вентиляція', (('вентиляція',), ('02-01-07', '02-01-08'))),
    ('Електрика', (('електротехнічні рішення', 'устаткування електротехнічних рішень'), ('02-01-09', '02-01-010'))),
    ('Пожежна безпека', (('пожежна безпека', 'устаткування пожежної безпеки', 'пнр, пожежна безпека'),
                         ('02-01-011', '02-01-012', '02-01-013'))),
    ('Блискавкозахист', (('захист від блискавки',), ('02-01-014',))),
    ('Благоустрій', (('благоустрій',), ('07-01-01',))),
])
USER = re.compile(r'^[СC]?1-\d|^МАТ', re.I)
FILL = {'збіг': 'E2EFDA', 'інша к-сть': 'FCE4D6', 'інший шифр': 'FFF2CC', 'немає в 235': 'F8CBAD', 'додано в 235': 'DDEBF7'}


def norm(s):
    return re.sub(r'[^0-9a-zа-яіїєґ]+', ' ', (s or '').lower()).strip()


def close(a, b):
    return a is not None and b is not None and abs(a - b) <= 0.01 * max(abs(a), abs(b), 1e-9)


def main():
    ours = read_rows()
    with open(os.path.join(ROOT, 'work', 'lk_235.csv'), encoding='utf-8') as f:
        final = list(csv.DictReader(f, delimiter=';'))
    for r in final:
        r['q'] = num(r['qty'])
        r['used'] = False
    wb = Workbook()
    summ = wb.active
    summ.title = 'Підсумок'
    summ.append(['Група', 'Наших позицій', 'Збіг', 'Інша к-сть', 'Інший шифр (за назвою)', 'Немає в 235',
                 'Позицій у 235', 'Додано в 235', 'Вартість доданого в 235 (прямі, грн)'])
    det = wb.create_sheet('Наші позиції')
    det.append(['Група', 'Наш ЛК', 'Тип', 'Наш шифр', 'Наше найменування', 'Од.', 'Наша к-сть', 'Статус',
                'ЛК 235', '№', 'Шифр 235', 'Варіант', 'Найменування 235', 'Од. 235', 'К-сть 235', 'Δ, %'])
    add = wb.create_sheet('Додано в 235')
    add.append(['Група', 'ЛК 235', 'Розділ', '№', 'Ознака', 'Шифр', 'Варіант', 'Коеф.', 'Найменування', 'Од.', 'К-сть',
                'Ціна од., грн', 'Сума, грн'])
    for g, (our_lks, f_lks) in GROUPS.items():
        mine = [r for r in ours if r['lk'] in our_lks]
        theirs = [r for r in final if r['lk'] in f_lks]
        st = dict.fromkeys(('збіг', 'інша к-сть', 'інший шифр', 'немає в 235'), 0)
        for r in mine:
            code, q = r['code'].strip(), num(r['qty'])
            m, how = None, ''
            if code and not USER.match(code):
                cands = [t for t in theirs if not t['used'] and t['code'] == code]
                if cands:
                    m = min(cands, key=lambda t: abs((t['q'] or 0) - (q or 0)))
                    how = 'збіг' if close(m['q'], q) else 'інша к-сть'
            if not m:
                best, score = None, 0.0
                for t in theirs:
                    if t['used']:
                        continue
                    s = difflib.SequenceMatcher(None, norm(r['name']), norm(t['name'])).ratio()
                    if s > score:
                        best, score = t, s
                if best and score >= 0.6:
                    m = best
                    if code and not USER.match(code):
                        how = 'інший шифр'  # our standard code was replaced by the estimator
                    else:
                        how = 'збіг' if close(m['q'], q) else 'інша к-сть'
            if not m and q:
                # same unit and quantity -> the estimator chose another norm/resource for the same item
                u = re.sub(r'\s+', '', r['unit'].lower()).rstrip('.')
                cands = [t for t in theirs if not t['used'] and close(t['q'], q)
                         and re.sub(r'\s+', '', t['unit'].lower()).rstrip('.') == u]
                if cands:
                    m = max(cands, key=lambda t: difflib.SequenceMatcher(None, norm(r['name']), norm(t['name'])).ratio())
                    how = 'інший шифр'
            if m:
                m['used'] = True
            st[how or 'немає в 235'] += 1
            d = round((m['q'] - q) / q * 100, 1) if m and q and m['q'] is not None else None
            det.append([g, r['lk'], r['type'], code, r['name'], r['unit'], q, how or 'немає в 235',
                        m['lk'] if m else '', m['n'] if m else '', ((m['flag'] + ' ') if m and m['flag'] else '') + (m['code'] if m else ''),
                        m['variant'] if m else '', m['name'] if m else '', m['unit'] if m else '', m['q'] if m else None, d])
            for c in det[det.max_row][:8]:
                c.fill = PatternFill('solid', fgColor=FILL[how or 'немає в 235'])
        extra, cost = 0, 0.0
        for t in theirs:
            if t['used']:
                continue
            extra += 1
            p = num(t['unit_price'])
            s = round(p * t['q'], 2) if p is not None and t['q'] is not None else None
            cost += s or 0
            add.append([g, t['lk'], t['section'], t['n'], t['flag'], t['code'], t['variant'], t['coef'], t['name'], t['unit'], t['q'], p, s])
        summ.append([g, len(mine), st['збіг'], st['інша к-сть'], st['інший шифр'], st['немає в 235'], len(theirs), extra, round(cost)])
    for ws, widths in ((summ, (22, 10, 8, 10, 12, 10, 10, 10, 14)),
                       (det, (16, 18, 5, 16, 50, 8, 10, 12, 10, 5, 18, 7, 50, 8, 10, 7)),
                       (add, (16, 10, 25, 5, 5, 16, 7, 12, 60, 8, 10, 12, 12))):
        for c in ws[1]:
            c.font = Font(bold=True)
        for i, w in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
    out = os.path.join(ROOT, 'output', 'Porivniannia_z_235.xlsx')
    wb.save(out)
    for r in summ.iter_rows(values_only=True):
        print(*r, sep='\t')


if __name__ == '__main__':
    main()
