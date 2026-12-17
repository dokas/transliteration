"""Extract work norms from the AVK-5 standard NDI file INF/Base/std1 into a CSV.

Record layout found in std1 (cp1251, little-endian uint16 length-prefixed strings):
    <len><code> [<len><old code Е..>] <len><name> <len><unit> <len><unit text> <4 bytes> <len><resources>
    resources: 'Z1.<труд>/Z2.<маш>/R<code>.<qty>/J<code>.<qty>/D<code>.<qty>/...'
std1 holds several editions of the norms; the block without old 'Е' codes is the current КНУ РЕКН (2021+).
Usage: python3 ndi_parse.py <std1> <out.csv>
"""
import csv
import re
import sys

CODE = re.compile(rb'([\x04-\x20])\x00(?=\xca[\xc1\xd0\xcc\xcf\xc2]\d)')
CODE_OK = re.compile(r'К[БРМПВ]\d{1,3}-\d{1,4}-\d{1,4}')


def pstr(b, o):
    n = int.from_bytes(b[o:o + 2], 'little')
    if n > 2000 or o + 2 + n > len(b):
        return None, o
    return b[o + 2:o + 2 + n].decode('cp1251', 'replace'), o + 2 + n


def is_text(s):
    return s is not None and all(c >= ' ' for c in s)


def main(src, out):
    b = open(src, 'rb').read()
    rows = []
    for m in CODE.finditer(b):
        n = m.group(1)[0]
        code = b[m.end():m.end() + n].decode('cp1251', 'replace')
        if not CODE_OK.fullmatch(code):
            continue
        o = m.end() + n
        s, o2 = pstr(b, o)
        old = ''
        if is_text(s) and re.fullmatch(r'[ЕEР]\d[\w\-]*', s or ''):
            old, o = s, o2
            s, o2 = pstr(b, o)
        if not is_text(s) or len(s) < 5:
            continue
        name, o = s, o2
        unit, o = pstr(b, o)
        unit_text, o = pstr(b, o)
        if not (is_text(unit) and is_text(unit_text)):
            continue
        res, _ = pstr(b, o + 4)
        rows.append([m.start(), code, old, name, unit, unit_text, res if is_text(res) else ''])
    with open(out, 'w', encoding='utf-8', newline='') as f:
        w = csv.writer(f, delimiter=';')
        w.writerow(['offset', 'code', 'old_code', 'name', 'unit', 'unit_text', 'resources'])
        w.writerows(rows)
    print(len(rows), 'records ->', out)


if __name__ == '__main__':
    main(*sys.argv[1:3])
