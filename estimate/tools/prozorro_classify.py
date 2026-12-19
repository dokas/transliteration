"""Rank cached Prozorro tenders (from prozorro_scan.py) by how useful their public files are for learning estimates.
Tier A: customer's AVK file (.ims/.imd or an AVK zip) + project; B: customer's estimate printouts/tables + project;
C: customer's AVK file or estimate without project; D: ВОР + winner's AVK file (contractor's estimate).
Usage: python3 prozorro_classify.py <tenders dir> <out.xlsx>
"""
import glob
import json
import re
import sys

from openpyxl import Workbook
from openpyxl.styles import Font

AVK = re.compile(r'\.(imd|ims\d?|imz)$|авк|avk', re.I)
EST = re.compile(r'кошторис|зкр|зведен\w* кошт|локальн|(^|[^а-яіїєa-z])лк[\d_ ]|кд_|_дц|договірн\w* цін|відомість ресурс|ресурсн\w* відом', re.I)
VOR = re.compile(r'відомість обсяг|\bвор\b|_воб|дефектн', re.I)
PRJ = re.compile(r'(проект|проєкт)(?!\w* договор)|пкд|креслен|\bрп\b|пояснювальн|(^|[^а-яіїєa-z])(ар|кр|кз|ов|вк|ем|еп|гп|тх|пз|ос|нвк|нк|аб|ес|ео)([\d_ .-]|$)|том\b|том[ _\d]|альбом|експертн\w* звіт', re.I)
ARCH = re.compile(r'\.(zip|rar|7z)$', re.I)
BAD = re.compile(r'розроб\w* про[еє]ктн|виготовлен\w* про[еє]кт|експертиз|про[еє]ктно-кошторисн\w* документац|обстеж|технічн\w* нагляд|авторськ\w* нагляд', re.I)


def docs(t):
    td = [x['title'] for x in t.get('documents') or [] if not x['title'].endswith('.p7s')]
    bd = [x['title'] for b in t.get('bids') or [] for x in (b.get('documents') or []) + (b.get('financialDocuments') or [])
          if not x['title'].endswith('.p7s')]
    return td, bd


def classify(t):
    td, bd = docs(t)
    c_avk = [x for x in td if AVK.search(x)]
    c_est = [x for x in td if EST.search(x)]
    vor = [x for x in td if VOR.search(x)]
    prj = [x for x in td if (PRJ.search(x) or ARCH.search(x)) and x not in c_avk and x not in c_est]
    b_avk = [x for x in bd if re.search(r'\.(imd|ims\d?)$', x, re.I)]
    tier = 'A' if c_avk and prj else 'B' if c_est and prj else 'C' if c_avk or c_est else 'D' if vor and b_avk else ''
    return tier, c_avk, c_est, vor, prj, b_avk


def main(tdir, out):
    rows = []
    for f in glob.glob(tdir + '/*.json'):
        t = json.load(open(f, encoding='utf-8'))
        if BAD.search(t.get('title', '')):
            continue
        tier, c_avk, c_est, vor, prj, b_avk = classify(t)
        if not tier:
            continue
        rows.append([tier, t['tenderID'], t.get('status'), (t.get('value') or {}).get('amount'), t.get('title', '')[:250],
                     (t.get('procuringEntity') or {}).get('name', '')[:120], len(c_avk), len(c_est), len(prj), len(b_avk),
                     ' | '.join(c_avk)[:500], ' | '.join(c_est)[:500], ' | '.join(vor)[:300], ' | '.join(prj)[:500], ' | '.join(b_avk)[:300],
                     f'https://prozorro.gov.ua/tender/{t["tenderID"]}'])
    rows.sort(key=lambda r: (r[0], -(r[3] or 0)))
    wb = Workbook()
    ws = wb.active
    ws.title = 'Кандидати'
    ws.append(['Клас', 'Тендер', 'Статус', 'Сума', 'Назва', 'Замовник', 'Файлів АВК замовника', 'Кошторисних', 'Проєктних',
               'АВК переможця', 'АВК замовника', 'Кошторис замовника', 'ВОР', 'Проєкт', 'АВК переможця (файли)', 'Посилання'])
    for r in rows:
        ws.append(r)
    for c in ws[1]:
        c.font = Font(bold=True)
    for col, w in zip('ABCDEFGHIJKLMNOP', [5, 24, 14, 14, 60, 30, 8, 8, 8, 8, 40, 40, 30, 50, 30, 45]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    wb.save(out)
    from collections import Counter
    print(len(rows), Counter(r[0] for r in rows))


if __name__ == '__main__':
    main(*sys.argv[1:3])
