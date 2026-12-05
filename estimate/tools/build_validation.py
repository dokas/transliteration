"""Validation workbook for an estimator: VOR ZMBP-26-161 vs previous estimate 1093 with prices from its PVR.

Output: estimate/output/Validatsiia_ZMBP-26-161.xlsx
"""
import csv
import difflib
import os
import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from build_xlsx import ROOT, group, read_rows, num, sheet_title

WORK = os.path.join(ROOT, 'work')
OUT = os.path.join(ROOT, 'output', 'Validatsiia_ZMBP-26-161.xlsx')
USER_CODE = re.compile(r'^[СC]?1-\d')

B = Font(bold=True)
FILL = {
    'low': PatternFill('solid', fgColor='FFF2CC'),
    'нова': PatternFill('solid', fgColor='E2EFDA'),
    'змінено': PatternFill('solid', fgColor='FCE4D6'),
    'sec': PatternFill('solid', fgColor='DDEBF7'),
    'head': PatternFill('solid', fgColor='D9D9D9'),
}
COLS = [('№', 5), ('Тип', 5), ('Шифр', 16), ('Найменування', 60), ('Од.', 10), ('К-сть ЗМБП-26-161', 12),
        ('К-сть 1093', 12), ('Δ, %', 8), ('Статус', 10), ('Формула / розрахунок', 30), ('Джерело (том, аркуш)', 18),
        ('Примітка укладача', 40), ('Імпорт Alt+F3', 14), ('Ціна 1093, грн/од', 12), ('Варіант 1093', 8),
        ('Назва ресурсу в 1093', 40), ('Обґрунтування ціни 1093', 30),
        ('Кошторисник: рішення', 14), ('Кошторисник: коментар', 40)]


def norm(s):
    return re.sub(r'[^0-9a-zа-яіїєґ]+', ' ', (s or '').lower()).strip()


def load_pvr():
    with open(os.path.join(WORK, 'pvr_1093.csv'), encoding='utf-8') as f:
        return list(csv.DictReader(f, delimiter=';'))


def match(row, pvr, by_code):
    code = row['code'].strip()
    name = norm(row['name'])
    cands = by_code.get(code)
    if cands:
        return max(cands, key=lambda p: difflib.SequenceMatcher(None, name, norm(p['name'])).ratio()), 'за шифром'
    if row['type'].upper()[:1] in ('M', 'E'):
        best, score = None, 0.0
        for p in pvr:
            s = difflib.SequenceMatcher(None, name, norm(p['name'])).ratio()
            if s > score:
                best, score = p, s
        if best and score >= 0.72:
            return best, f'аналог за назвою ({score:.0%})'
    return None, ''


def import_state(code, q):
    if not code or code.upper().startswith('МАТ'):
        return 'ні: без шифру'
    if q is None:
        return 'ні: к-сть'
    if USER_CODE.match(code):
        return 'лише з НДІ 1093'
    return 'так'


def main():
    pvr = load_pvr()
    by_code = {}
    for p in pvr:
        by_code.setdefault(p['code'], []).append(p)
    lks = group(read_rows())
    wb = Workbook()
    info = wb.active
    info.title = 'Як перевіряти'
    for line in [
        'Валідація кошторису ЗМБП-26-161 (реконструкція корпусу № 4, вул. Відінська, Рівне)',
        '',
        'Що це: відомість обсягів робіт за 13 ЛК, складена з томів 1–12 РП ЗМБП-26-161, з порівнянням із попереднім кошторисом 1093 (ЗМБП-25-150).',
        'Ціни 1093 — з Підсумкової відомості ресурсів ДЦ 1093 (поточна ціна за одиницю з транспортом і ЗСВ).',
        '',
        'Кольори рядків: зелений — нова позиція; помаранчевий — змінилась кількість; жовтий — шифр/обсяг підібрано з низькою впевненістю.',
        'Колонка «Імпорт Alt+F3»: так — рядок є у файлах AVK_txt; «лише з НДІ 1093» — шифр з НДІ користувача 1093 (файли AVK_txt_NDI_1093);',
        '    «ні: без шифру» — новий ресурс, вноситься вручну (варіантом стандартного ресурсу або в НДІ користувача).',
        '',
        'Що зробити кошториснику: у колонці «Кошторисник: рішення» вибрати OK / Виправити / Видалити / Питання і за потреби написати коментар.',
        'Пріоритет перевірки: 1) жовті рядки; 2) помаранчеві з |Δ| > 20 %; 3) аркуш «Питання до проєкту»; 4) нові позиції (зелені).',
        'Після перевірки поверніть файл — правки буде перенесено у файли імпорту.',
    ]:
        info.append([line])
    info['A1'].font = Font(bold=True, size=13)
    info.column_dimensions['A'].width = 150

    toc = wb.create_sheet('Зміст')
    toc.append(['ЛК', 'Найменування', 'Позицій', 'Нових', 'Змінено', 'Низька впевненість', 'Без шифру'])
    for c in toc[1]:
        c.font = B
    dv_values = '"OK,Виправити,Видалити,Питання"'
    for i, (lk, rows) in enumerate(lks.items(), 1):
        ws = wb.create_sheet(sheet_title(i, lk))
        ws.append([f'ЛК 02-01-{i:02d} {lk}'])
        ws['A1'].font = Font(bold=True, size=12)
        ws.append([c for c, _ in COLS])
        for j, (c, w) in enumerate(COLS, 1):
            cell = ws.cell(2, j)
            cell.font = B
            cell.fill = FILL['head']
            cell.alignment = Alignment(wrap_text=True, vertical='center')
            ws.column_dimensions[get_column_letter(j)].width = w
        dv = DataValidation(type='list', formula1=dv_values, allow_blank=True)
        ws.add_data_validation(dv)
        stat = {'нова': 0, 'змінено': 0, 'low': 0, 'nocode': 0}
        sec, n = None, 0
        for r in rows:
            if r['razdil'] and r['razdil'] != sec:
                sec = r['razdil']
                ws.append(['', '', '', f'Розділ: {sec}'])
                for c in ws[ws.max_row]:
                    c.fill = FILL['sec']
                    c.font = B
            n += 1
            q, o = num(r['qty']), num(r['old_qty'])
            if o is None:
                st = 'нова'
            elif q is not None and abs(q - o) <= 1e-6 * max(1, abs(o)):
                st = 'без змін'
            else:
                st = 'змінено'
            d = round((q - o) / o * 100, 1) if q is not None and o else None
            p, how = match(r, pvr, by_code) if r['type'].upper()[:1] in ('M', 'E') else (None, '')
            imp = import_state(r['code'].strip(), q)
            ws.append([n, r['type'], r['code'], r['name'], r['unit'], q, o, d, st, r['formula'], r['source'], r['note'], imp,
                       num(p['price']) if p else None, p['variant'] if p else '',
                       (f"{p['name']} [{how}]" if p else ''), p['source'] if p else '', '', ''])
            dv.add(ws.cell(ws.max_row, 18))
            low = 'low' in r['note'].lower()
            fill = FILL['low'] if low else FILL.get(st)
            if fill:
                for c in ws[ws.max_row][:13]:
                    c.fill = fill
            for col in (4, 10, 12, 16, 17):
                ws.cell(ws.max_row, col).alignment = Alignment(wrap_text=True, vertical='top')
            stat['low'] += low
            stat['nocode'] += imp.startswith('ні')
            if st in stat:
                stat[st] += 1
        ws.freeze_panes = 'E3'
        ws.auto_filter.ref = f'A2:{get_column_letter(len(COLS))}{ws.max_row}'
        toc.append([f'02-01-{i:02d}', lk, n, stat['нова'], stat['змінено'], stat['low'], stat['nocode']])
    for col, w in zip('ABCDEFG', (10, 40, 9, 8, 9, 12, 10)):
        toc.column_dimensions[col].width = w

    q = wb.create_sheet('Питання до проєкту')
    q.column_dimensions['A'].width = 150
    q.column_dimensions['B'].width = 50
    q.append(['Питання / розбіжність', 'Кошторисник: рішення / коментар'])
    for c in q[1]:
        c.font = B
    md = os.path.join(ROOT, 'output', 'Pytannia_ta_rozbizhnosti.md')
    for line in open(md, encoding='utf-8'):
        line = line.rstrip()
        if line.startswith('## '):
            q.append([line[3:]])
            q.cell(q.max_row, 1).font = B
        elif line.startswith('- '):
            q.append([line[2:]])
    wb.save(OUT)
    print('saved', OUT)


if __name__ == '__main__':
    main()
