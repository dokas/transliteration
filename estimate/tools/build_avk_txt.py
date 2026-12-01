"""Build AVK-5 text import files ("Внесення групи рядків із текстового файлу", Alt+F3) from estimate/work/vor_*.csv.

Format reverse-engineered from an AVK-5 3.11.6 export ("Виведення виділеної групи позицій у текстовий файл"):
    cp1251, CRLF, every line ':<type>`field`...*'
    :Л*                                   file sign
    :К`Локальний кошторис на <name>*       local estimate header
    :S`<section name>*                     section header
    :П`<code>`<qty>`<coef text>`<work type>`<coef formula>```<note>*   position (work or resource)
Rows without a code (new user resources 'МАТ') cannot be imported by code; they are listed in
output/AVK_txt/00_resursy_bez_shyfru.xlsx for manual entry into the user NDI.
"""
import glob
import os

from openpyxl import Workbook
from openpyxl.styles import Font

from build_xlsx import ROOT, group, read_rows, num
from build_avk_import import CP1251_FIX, safe

OUT = os.path.join(ROOT, 'output', 'AVK_txt')


def clean(s):
    return s.translate(CP1251_FIX).replace('`', "'").replace('*', 'x').replace('\r', ' ').replace('\n', ' ').strip()


def qty(q):
    return ('%.6f' % q).rstrip('0').rstrip('.').replace('.', ',')


def main():
    os.makedirs(OUT, exist_ok=True)
    for f in glob.glob(os.path.join(OUT, '*')):
        os.remove(f)
    missing = Workbook()
    ws = missing.active
    ws.title = 'Без шифру'
    ws.append(['ЛК', 'Файл', 'Після позиції (шифр)', 'Тип', 'Найменування', 'Од.', 'Кількість', 'Джерело', 'Примітка'])
    for c in ws[1]:
        c.font = Font(bold=True)
    for i, (lk, rows) in enumerate(group(read_rows()).items(), 1):
        name = f'{i:02d}_{safe(lk)}.txt'
        lines = [':Л*', f':К`Локальний кошторис на {clean(lk[:1].upper() + lk[1:])}*']
        sec, last_code, n = None, '', 0
        for r in rows:
            if r['razdil'] and r['razdil'] != sec:
                sec = r['razdil']
                lines.append(f':S`{clean(sec)}*')
            code, q = r['code'].strip(), num(r['qty'])
            if not code or code.upper().startswith('МАТ') or q is None:
                ws.append([lk, name, last_code, r['type'], r['name'], r['unit'], q, r['source'], r['note']])
                continue
            lines.append(f':П`{clean(code)}`{qty(q)}``````*')
            n += 1
            if (r['type'] or 'W').upper().startswith('W'):
                last_code = code
        with open(os.path.join(OUT, name), 'w', encoding='cp1251', newline='') as fh:
            fh.write('\r\n'.join(lines) + '\r\n')
        print(f'{n:4d}  {name}')
    ws.column_dimensions['E'].width = 70
    missing.save(os.path.join(OUT, '00_resursy_bez_shyfru.xlsx'))
    print('without code:', ws.max_row - 1)


if __name__ == '__main__':
    main()
