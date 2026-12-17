"""Hybrid norm choice, step 1: shortlist of NDI norms for every work that needs a decision.

For each work row: the whole NDI table of our current code (КБx-y-*) and the tables of the best name matches,
with names and units, so the norm can be chosen by parameters (diameter, thickness, mass...) and by the
technical part of the collection. Rows are selected by ids: '<vor file>:<row number>' printed in the output.
Usage: python3 ndi_shortlist.py <ndi_all.csv> <out.md> [statuses=Замінити,Перевірити,Немає в НДІ] [extra ids file]
"""
import os
import re
import sys
from collections import Counter, defaultdict

from build_xlsx import read_rows
from ndi_pick import Index, WORK, base_unit, stems


def table(code):
    m = re.match(r'^(К[БРМПВ]\d+-\d+)-', code)
    return m.group(1) if m else code


def main(ndi, out, statuses='Замінити,Перевірити,Немає в НДІ', extra=None):
    ix = Index(ndi)
    tables = defaultdict(list)
    for n in ix.norms:
        tables[table(n['code'])].append(n)
    for t in tables.values():
        t.sort(key=lambda n: int(n['code'].rsplit('-', 1)[1]))
    want = set(statuses.split(','))
    ids = set(open(extra).read().split()) if extra else set()
    lines, k = [], 0
    for i, r in enumerate(read_rows()):
        code = (r['code'] or '').strip()
        if not WORK.match(code):
            continue
        rid = f'{i}'
        own = ix.by_code.get(code)
        q = Counter(stems(r['name']))
        fit = ix.sim(q, ix.norms.index(own)) + (0.08 if base_unit(own['unit']) == base_unit(r['unit']) else 0) if own else None
        cands = ix.search(r['name'], r['unit'], code, k=8)
        top = cands[0][0] if cands else 0
        st = 'Немає в НДІ' if not own else 'OK' if (fit >= 0.45 or cands and cands[0][1]['code'] == code or fit >= top - 0.05) \
            else 'Перевірити' if fit >= 0.25 else 'Замінити'
        if st not in want and rid not in ids:
            continue
        k += 1
        lines.append(f'### [{rid}] {r["lk"]} / {r["razdil"]}')
        lines.append(f'Робота: {r["name"]} | од. {r["unit"]} | к-сть {r["qty"]} | {r["formula"]}')
        lines.append(f'Наш шифр: {code} — {own["name"] if own else "НЕМАЄ В НДІ"}')
        shown = []
        for t in [table(code)] + [table(c[1]['code']) for c in cands]:
            if t in shown or t not in tables or len(shown) >= 4:
                continue
            shown.append(t)
            lines.append(f'  Таблиця {t}:')
            for n in tables[t][:30]:
                lines.append(f'    {n["code"]} | {n["name"][:150]} | {n["unit"]}')
        lines.append('')
    open(out, 'w', encoding='utf-8').write('\n'.join(lines))
    print(k, 'rows ->', out)


if __name__ == '__main__':
    main(*sys.argv[1:])
