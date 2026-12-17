"""Hybrid norm choice, step 2: merge picks (id;code;confidence;reason), check codes against the NDI,
measure accuracy on the estimator's substitutions in 235 and write Pidbir_norm_hybrid.xlsx.
Usage: python3 ndi_hybrid_report.py <ndi_all.csv> <picks dir> <answers.json> <out.xlsx>
"""
import csv
import glob
import json
import os
import re
import sys
from collections import Counter

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from build_xlsx import read_rows
from ndi_pick import Index


def table(c):
    m = re.match(r'^(К[БРМПВ]\d+-\d+)-', c or '')
    return m.group(1) if m else c


def main(ndi, pdir, answers, out):
    ix = Index(ndi)
    rows = read_rows()
    picks = {}
    for f in sorted(glob.glob(os.path.join(pdir, 'picks_*.csv'))):
        for p in csv.DictReader(open(f, encoding='utf-8'), delimiter=';'):
            picks[p['id'].strip()] = p
    ans = json.load(open(answers, encoding='utf-8'))
    stat, by_conf = Counter(), {}
    for rid, right in ans.items():
        p = picks.get(rid)
        got = (p['code'].strip() if p else '')
        conf = p['confidence'].strip() if p else '—'
        top1 = ix.search(rows[int(rid)]['name'], rows[int(rid)]['unit'], rows[int(rid)]['code'], k=1)
        top1 = top1[0][1]['code'] if top1 else ''
        hit = 'точно' if got == right else 'та ж таблиця' if table(got) == table(right) else 'ні'
        stat[hit] += 1
        stat['top1 ' + ('так' if top1 == right else 'ні')] += 1
        by_conf.setdefault(conf, Counter())[hit] += 1
    wb = Workbook()
    ws = wb.active
    ws.title = 'Вибір норм'
    hdr = ['id', 'ЛК', 'Розділ', 'Робота', 'Од.', 'К-сть', 'Наш шифр', 'Назва в НДІ (наш)', 'Обраний шифр',
           'Назва в НДІ (обраний)', 'Од. НДІ', 'Впевненість', 'Обґрунтування', 'Змінено', 'Шифр у 235', 'Збіг з 235']
    ws.append(hdr)
    fills = {'висока': 'C6EFCE', 'середня': 'FFEB9C', 'низька': 'FFC7CE'}
    for rid in sorted(picks, key=int):
        p, r = picks[rid], rows[int(rid)]
        code = p['code'].strip()
        own, new = ix.by_code.get(r['code'].strip()), ix.by_code.get(code)
        right = ans.get(rid, '')
        hit = '' if not right else 'точно' if code == right else 'та ж таблиця' if table(code) == table(right) else 'ні'
        ws.append([int(rid), r['lk'], r['razdil'], r['name'], r['unit'], r['qty'], r['code'],
                   own['name'] if own else 'НЕМАЄ В НДІ', code, new['name'] if new else 'НЕМАЄ В НДІ',
                   new['unit'] if new else '', p['confidence'].strip(), p['reason'].strip(),
                   'так' if code != r['code'].strip() else '', right, hit])
        c = fills.get(p['confidence'].strip())
        if c:
            ws.cell(ws.max_row, 12).fill = PatternFill('solid', fgColor=c)
    for i, w in enumerate([5, 14, 18, 50, 8, 9, 12, 45, 12, 45, 9, 11, 60, 8, 12, 12], 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.freeze_panes = 'A2'
    s = wb.create_sheet('Точність')
    n = len(ans)
    s.append(['Перевірка на замінах кошторисника в 235', n])
    s.append(['Гібрид: точно', stat['точно']])
    s.append(['Гібрид: та ж таблиця (інший пункт)', stat['та ж таблиця']])
    s.append(['Гібрид: інша таблиця', stat['ні']])
    s.append(['Лише пошук за назвою: top1 точно', stat['top1 так']])
    s.append([])
    s.append(['Впевненість', 'точно', 'та ж таблиця', 'ні'])
    for k, v in sorted(by_conf.items()):
        s.append([k, v['точно'], v['та ж таблиця'], v['ні']])
    conf = Counter(p['confidence'].strip() for p in picks.values())
    s.append([])
    s.append(['Усього рядків', len(picks)] + [f'{k}: {v}' for k, v in conf.items()])
    s.append(['Без шифру в НДІ', sum(1 for p in picks.values() if p['code'].strip() not in ix.by_code)])
    s.column_dimensions['A'].width = 45
    wb.save(out)
    for row in s.iter_rows(values_only=True):
        print(*[x for x in row if x is not None])


if __name__ == '__main__':
    main(*sys.argv[1:5])
