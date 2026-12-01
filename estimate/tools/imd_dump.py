"""Best-effort dump of AVK-5 .imd file: positions (code, qty, unit, name) and headers in file order."""
import sys, re, struct, csv

OK = set(range(0x20, 0x7f)) | set(range(0xc0, 0x100)) | {0xa8, 0xaa, 0xaf, 0xb2, 0xb3, 0xb4, 0xb8, 0xba, 0xbf, 0xb9, 0xab, 0xbb, 0x96, 0x97, 0x92, 0x93, 0x94, 0x01, 0x03, 0x09, 0x0a, 0x0d}
CODE = re.compile(r'^(КБ|КР|КМ|КП|КН|РН|ЕН|Д|С|М)\d{1,4}(-[\dA-Za-zА-Яа-яІі]{1,8}){1,6}$')


def strings(d):
    p, n = 0, len(d)
    while p < n - 2:
        ln = d[p] | d[p + 1] << 8
        b = d[p + 2:p + 2 + ln]
        if 2 <= ln <= 2000 and len(b) == ln and all(x in OK for x in b) and any(x >= 0x41 for x in b):
            yield p, b.decode('cp1251').replace('\x03', ' ').replace('\x01', '').replace('\r', ' ').replace('\n', ' ').strip()
            p += 2 + ln
        else:
            p += 1


M1 = struct.pack('<d', -1.0)


def qty(d, off):
    """Quantity is stored twice, 22 bytes after a pair of -1.0 doubles, ~1.5 KB before the code string."""
    for k in range(1530, 1600):
        a0 = off - k - 22
        if a0 < 8 or d[a0:a0 + 8] != M1 or d[a0 + 8:a0 + 16] != M1:
            continue
        a = struct.unpack_from('<d', d, off - k)[0]
        b = struct.unpack_from('<d', d, off - k + 8)[0]
        if a == b and 0 < abs(a) < 1e9:
            return a
    return None


def main(path, out):
    d = open(path, 'rb').read()
    s = list(strings(d))
    rows, i = [], 0
    while i < len(s):
        off, t = s[i]
        q = qty(d, off) if CODE.match(t) else None
        if q is not None:
            rec = s[i + 1:i + 8]
            formula = rec[0][1] if rec and rec[0][1].startswith('R') and '(' in rec[0][1] else ''
            rest = [x[1] for x in rec if x[1] != formula]
            name = rest[0] if rest else ''
            unit = rest[1] if len(rest) > 1 and len(rest[1]) < 30 else ''
            rows.append(['POS', hex(off), t, name, unit, q, formula])
            j = i + 1
            while j < len(s) and s[j][0] - off < 1400 and not CODE.match(s[j][1]):
                j += 1
            # keep last long name variant (with material spec)
            i = j
            continue
        if len(t) > 3 and not t.startswith(('Z1.', 'R', 'яяяя')) and t not in ('Демонтаж',):
            rows.append(['TXT', hex(off), '', t, '', '', ''])
        i += 1
    with open(out, 'w', newline='', encoding='utf-8') as f:
        csv.writer(f, delimiter=';').writerows([['type', 'offset', 'code', 'name', 'unit', 'qty', 'formula']] + rows)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
