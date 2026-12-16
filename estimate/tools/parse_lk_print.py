"""Parse AVK-5 local estimate printouts (ЛК1/ЛК2 *.rtf converted to HTML by LibreOffice) into one CSV.

Usage: python3 parse_lk_print.py <out.csv> <LK.html> [...]
Columns: lk;lk_name;section;n;flag;code;variant;coef;name;unit;qty;unit_price
  flag: '&' added resource / '+' replacing resource (AVK marks), '' otherwise
  coef: text after the code in the code cell (e.g. 'тех.ч. п.1.3.16 к(труд)=1,1'), if any
"""
import csv
import html
import os
import re
import sys

def cells(t):
    for r in re.findall(r'<tr.*?</tr>', t, re.S | re.I):
        c = [re.sub(r'\s+', ' ', html.unescape(re.sub(r'<[^>]+>', ' ', x))).strip()
             for x in re.findall(r'<td.*?</td>', r, re.S | re.I)]
        if any(c):
            yield c


def split_code(s):
    s = s.strip()
    flag = s[:1] if s[:1] in '&+' else ''
    s = s.lstrip('&+').strip()
    s = re.sub(r'-\s+(?=[А-ЯA-ZІЇЄҐ0-9][А-ЯA-ZІЇЄҐ0-9\-]*(?:\s|$))', '-', s)  # code wrapped by AVK after a hyphen
    var = ''
    m = re.search(r'варіант\s*(\d+)', s)
    if m:
        var = m.group(1)
        s = (s[:m.start()] + ' ' + s[m.end():]).strip()
    # code = leading token(s) joined where AVK wrapped them ('С1-1-1-1- 1-5-56')
    m = re.match(r'^([A-ZА-ЯІЇЄҐa-zа-яіїєґ]*\d[\w\-]*)\s*(.*)$', s)
    if not m:
        return flag, s, var, ''
    return flag, re.sub(r'\s+', '', m.group(1)), var, m.group(2).strip()


def parse(path):
    t = open(path, encoding='utf-8', errors='replace').read()
    lk, lk_name, sec, out = '', '', '', []
    for c in cells(t):
        j = ' '.join(c)
        m = re.search(r'Локальний кошторис.*?№\s*([\d\-]+)', j)
        if m and not lk:
            lk = m.group(1)
            continue
        if lk and not lk_name and len(c) == 1 and c[0].startswith('на '):
            lk_name = c[0][3:]
            continue
        m = re.match(r'Розд[iі]л\s*\d+\.\s*(.*)', c[2] if len(c) > 2 else '')
        if m and not c[0]:
            sec = m.group(1)
            continue
        if len(c) >= 6 and re.fullmatch(r'\d+', c[0]) and re.search(r'\d', c[1]) and c[1] != '2':
            flag, code, var, coef = split_code(c[1])
            price = c[5].split(' ')[0] if c[5] else ''
            out.append([lk, lk_name, sec, c[0], flag, code, var, coef, c[2], c[3].replace(' ', ''), c[4], price])
    return out


def main(out, *files):
    rows = []
    for f in files:
        r = parse(f)
        print(f'{len(r):4d}  {os.path.basename(f)}')
        rows += r
    with open(out, 'w', encoding='utf-8', newline='') as fh:
        w = csv.writer(fh, delimiter=';')
        w.writerow(['lk', 'lk_name', 'section', 'n', 'flag', 'code', 'variant', 'coef', 'name', 'unit', 'qty', 'unit_price'])
        w.writerows(rows)
    print(len(rows), 'positions ->', out)


if __name__ == '__main__':
    main(*sys.argv[1:])
