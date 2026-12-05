"""Convert AVK text import files (:Л / :К / :S / :П ...) into Excel files for
"Внесення групи рядків із файлу у форматі XLS" (Shift+M, answer "Ні" = Excel).

Layout per AVK help "Введення в АВК з файлів EXCEL", section 4 (sheet 1, no empty rows):
    row 1:  A=':Л'                                  file sign
    rows:   A=type  К | П | S | L | R | N | И        (no colon)
      К:  B=text
      S:  B=section name
      П:  B=code  C=qty (text, decimal comma)  D=обґрунтування  E=код виду робіт
          F=числові параметри (Н1=1,1#Н15=1,2)  G=зарплата  H=ринкова розцінка  I=зворотний матеріал  J=примітка
      L:  B=Н..=..#...     R/N: B=Н1#Н2...      И: B=25=17,6
Usage: python3 build_avk_xls.py <file.txt> [...]   -> <file>.xls and <file>.xlsx next to each txt
"""
import os
import subprocess
import sys

from openpyxl import Workbook


def num(s):
    # AVK reads numeric cells as '1.2' and rejects the dot (Помилка 39): keep quantity as text with a decimal comma
    return s.replace(' ', '').replace('\u00a0', '').replace('.', ',')


def rows_from_txt(path):
    rows = []
    for line in open(path, encoding='cp1251').read().splitlines():
        line = line.strip()
        if not line.startswith(':'):
            continue
        f = line[1:].rstrip('*').split('`')
        typ, rest = f[0], f[1:]
        if typ == 'Л':
            rows.append([':Л'])
            continue
        if typ == 'П' and len(rest) > 1:
            rest[1] = num(rest[1])
        while rest and rest[-1] == '':
            rest.pop()
        rows.append([typ] + [v if v != '' else None for v in rest])
    return rows


def convert(path):
    base = os.path.splitext(path)[0]
    wb = Workbook()
    ws = wb.active
    ws.title = 'Лист1'
    for r in rows_from_txt(path):
        ws.append(r)
    for row in ws.iter_rows(min_col=2, max_col=3):
        for c in row:
            c.number_format = '@'
    wb.save(base + '.xlsx')
    subprocess.run(['soffice', '--headless', '--convert-to', 'xls', '--outdir', os.path.dirname(base) or '.', base + '.xlsx'],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    print(ws.max_row, 'rows ->', base + '.xls')


if __name__ == '__main__':
    for p in sys.argv[1:]:
        convert(p)
