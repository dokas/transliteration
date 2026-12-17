"""Norm picker: check the norm code of every work in our VOR against the AVK NDI and suggest candidates.

Input:  NDI table from ndi_parse.py (csv), work/vor_*.csv, optionally work/lk_235.csv (to measure accuracy)
Output: output/Pidbir_norm_NDI.xlsx
Usage:  python3 ndi_pick.py <ndi_all.csv>

Scoring: TF-IDF cosine between the work name and NDI norm names (word stems), plus bonuses for the same
base unit (м2, м3, т, шт ...) and the same collection (КБ8 ...) as our current code.
"""
import csv
import math
import os
import re
import sys
from collections import Counter, defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from build_xlsx import ROOT, read_rows

STOP = {'та', 'або', 'для', 'при', 'від', 'без', 'під', 'над', 'тип', 'мм', 'шт', 'по', 'на', 'із', 'з', 'до', 'що', 'типу'}
WORK = re.compile(r'^К[БРМПВ]\d')


def stems(s):
    out = []
    for w in re.findall(r'[a-zа-яіїєґ]+|\d+(?:[.,]\d+)?', (s or '').lower().replace("'", '')):
        if w in STOP or (not w[0].isdigit() and len(w) < 3):
            continue
        out.append(w if w[0].isdigit() else w[:6])
    return out


def base_unit(u):
    u = (u or '').lower().replace(' ', '').replace('.', '')
    u = re.sub(r'^\d+(?:,\d+)?', '', u)
    for k, v in (('м3', 'м3'), ('м2', 'м2'), ('компл', 'компл'), ('шт', 'шт'), ('кг', 'кг'), ('т', 'т'), ('м', 'м')):
        if u.startswith(k):
            return v
    return u


FAMILY = {'КБ': ('КБ', 'КР'), 'КР': ('КР', 'КБ'), 'КМ': ('КМ', 'КБ'), 'КП': ('КП',), 'КВ': ('КВ', 'КР', 'КБ')}


def coll(code):
    m = re.match(r'^(К[БРМПВ]\d+)-', code or '')
    return m.group(1) if m else ''


class Index:
    def __init__(self, path):
        best = {}
        for x in csv.DictReader(open(path, encoding='utf-8'), delimiter=';'):
            cur = best.get(x['code'])
            # prefer the current edition (no old code), then the later offset
            if cur is None or (not x['old_code'], int(x['offset'])) > (not cur['old_code'], int(cur['offset'])):
                best[x['code']] = x
        self.norms = list(best.values())
        self.by_code = best
        df = Counter()
        self.vec = []
        for n in self.norms:
            t = Counter(stems(n['name']))
            self.vec.append(t)
            df.update(t.keys())
        N = len(self.norms)
        self.idf = {w: math.log(N / c) for w, c in df.items()}
        self.inv = defaultdict(list)
        self.norm2 = []
        for i, t in enumerate(self.vec):
            for w in t:
                self.inv[w].append(i)
            self.norm2.append(math.sqrt(sum((c * self.idf[w]) ** 2 for w, c in t.items())) or 1)

    def sim(self, q, i):
        t = self.vec[i]
        num = sum(q[w] * self.idf.get(w, 0) * t[w] * self.idf.get(w, 0) for w in q if w in t)
        qn = math.sqrt(sum((c * self.idf.get(w, 0)) ** 2 for w, c in q.items())) or 1
        return num / qn / self.norm2[i]

    def search(self, name, unit='', code='', k=5):
        q = Counter(stems(name))
        cand = set()
        for w in q:
            if self.idf.get(w, 0) > 1.0:
                cand.update(self.inv.get(w, ()))
        bu, cl = base_unit(unit), coll(code)
        fam = FAMILY.get(code[:2], ('КБ', 'КР'))
        scored = []
        for i in cand:
            n = self.norms[i]
            if n['code'][:2] not in fam:
                continue
            s = self.sim(q, i)
            if bu and base_unit(n['unit']) == bu:
                s += 0.08
            if cl and coll(n['code']) == cl:
                s += 0.15
            scored.append((s, i))
        scored.sort(reverse=True)
        return [(round(s, 3), self.norms[i]) for s, i in scored[:k]]


def main(ndi_path):
    ix = Index(ndi_path)
    final = {}
    p235 = os.path.join(ROOT, 'work', 'lk_235.csv')
    if os.path.exists(p235):
        final = {r['code'] for r in csv.DictReader(open(p235, encoding='utf-8'), delimiter=';')}
    wb = Workbook()
    ws = wb.active
    ws.title = 'Підбір норм'
    ws.append(['ЛК', 'Розділ', 'Наше найменування', 'Од.', 'Наш шифр', 'Назва нашого шифру в НДІ', 'Відповідність',
               'Статус', 'Кандидат 1', 'Назва 1', 'Од. 1', 'Бал 1', 'Кандидат 2', 'Назва 2', 'Кандидат 3', 'Назва 3',
               'Наш шифр є в 235', 'Кандидат 1 є в 235'])
    fills = {'OK': 'E2EFDA', 'Перевірити': 'FFF2CC', 'Замінити': 'F8CBAD', 'Немає в НДІ': 'F8CBAD'}
    stat = Counter()
    for r in read_rows():
        code = (r['code'] or '').strip()
        if not WORK.match(code):
            continue
        own = ix.by_code.get(code)
        q = Counter(stems(r['name']))
        if own:
            i = ix.norms.index(own)
            fit = round(ix.sim(q, i) + (0.08 if base_unit(own['unit']) == base_unit(r['unit']) else 0), 3)
        else:
            fit = None
        cands = ix.search(r['name'], r['unit'], code)
        top = cands[0][0] if cands else 0
        if not own:
            st = 'Немає в НДІ'
        elif fit >= 0.45 or (cands and cands[0][1]['code'] == code) or fit >= top - 0.05:
            st = 'OK'
        elif fit >= 0.25:
            st = 'Перевірити'
        else:
            st = 'Замінити'
        stat[st] += 1
        c = cands + [(None, None)] * 3
        ws.append([r['lk'], r['razdil'], r['name'], r['unit'], code, own['name'] if own else '', fit, st,
                   c[0][1]['code'] if c[0][1] else '', c[0][1]['name'] if c[0][1] else '', c[0][1]['unit'] if c[0][1] else '', c[0][0],
                   c[1][1]['code'] if c[1][1] else '', c[1][1]['name'] if c[1][1] else '',
                   c[2][1]['code'] if c[2][1] else '', c[2][1]['name'] if c[2][1] else '',
                   'так' if code in final else '', 'так' if c[0][1] and c[0][1]['code'] in final else ''])
        for cell in ws[ws.max_row][:8]:
            cell.fill = PatternFill('solid', fgColor=fills[st])
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for col, w in zip('ABCDEFGHIJKLMNOPQR', (16, 16, 50, 8, 11, 50, 8, 11, 11, 50, 8, 6, 11, 40, 11, 40, 8, 8)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'D2'
    ws.auto_filter.ref = ws.dimensions
    out = os.path.join(ROOT, 'output', 'Pidbir_norm_NDI.xlsx')
    wb.save(out)
    print(dict(stat), '->', out)


if __name__ == '__main__':
    main(sys.argv[1])
