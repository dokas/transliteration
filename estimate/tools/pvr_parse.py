"""Parse AVK-5 'Підсумкова відомість ресурсів' (RTF -> HTML via LibreOffice) into a CSV price reference.

Usage: python3 pvr_parse.py <PVR.html> <out.csv>
Output columns: section;code;variant;name;unit;qty;price;price_supplier;transport;zsv;source
"""
import csv
import html
import re
import sys


def cells(t):
    for r in re.findall(r'<tr.*?</tr>', t, re.S | re.I):
        yield [re.sub(r'\s+', ' ', html.unescape(re.sub(r'<[^>]+>', ' ', c))).strip()
               for c in re.findall(r'<td.*?</td>', r, re.S | re.I)]


def first(v):
    return v.split(' ')[0] if v else ''


def main(src, out):
    t = open(src, encoding='utf-8', errors='replace').read()
    sec, res = None, []
    for r in cells(t):
        j = ' '.join(r)
        for key, name in (('I. Витрати труда', 'I'), ('II. Будівельні машини', 'II'),
                          ('III. Будівельні матеріали', 'III'), ('IV. Устаткування', 'IV')):
            if key in j:
                sec = name
        if sec not in ('III', 'IV') or len(r) < 9 or not re.match(r'^\d+$', r[0]) or not r[1] or r[1] == '2':
            continue
        raw = r[1].lstrip('&+').replace(' ', '')
        m = re.match(r'^(.*?)(?:варіант(\d+))?$', raw)
        code, var = m.group(1), m.group(2) or ''
        src_txt = re.sub(r'\s*УКРАЇНА$', '', r[9]).replace(' ', '') if len(r) > 9 else ''
        res.append([sec, code, var, r[2], r[3], r[4], first(r[5]), first(r[6]), first(r[7]), first(r[8]), src_txt])
    with open(out, 'w', encoding='utf-8', newline='') as f:
        w = csv.writer(f, delimiter=';')
        w.writerow(['section', 'code', 'variant', 'name', 'unit', 'qty', 'price', 'price_supplier', 'transport', 'zsv', 'source'])
        w.writerows(res)
    print(len(res), 'resources')


if __name__ == '__main__':
    main(*sys.argv[1:3])
