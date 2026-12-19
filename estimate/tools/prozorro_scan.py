"""Find Prozorro construction tenders whose public documents contain both a project and an estimate.
Usage: python3 prozorro_scan.py <out_dir> <pages per query> [query ...]
Writes <out_dir>/tenders/<tenderID>.json (full tender) and <out_dir>/scan.csv (one row per tender with doc scores).
"""
import csv
import json
import os
import re
import sys
import time
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor

SEARCH = 'https://prozorro.gov.ua/api/search/tenders'
SUMMARY = 'https://prozorro.gov.ua/api/tenders/{}/summary'
TENDER = 'https://public.api.openprocurement.org/api/2.5/tenders/{}'
QUERIES = ['реконструкція адміністративної будівлі', 'капітальний ремонт адміністративної будівлі',
           'реконструкція нежитлової будівлі', 'капітальний ремонт будівлі', 'реконструкція будівлі',
           'нове будівництво адміністративної будівлі', 'капітальний ремонт приміщень']
EST = re.compile(r'кошторис|зкр|зведен|локальн|\bлк\b|договірн\w* цін|\bдц\b|відомість ресурс|ресурсн|\.(imd|ims|ims\d|avk)\b|кошт|розрахун\w* вартост', re.I)
PRJ = re.compile(r'проект|проєкт|пкд|креслен|\bрп\b|\bпз\b|пояснювальн|\bар\b|\bкр\b|\bкз\b|\bов\b|\bвк\b|\bем\b|\bгп\b|том|альбом|специфікац|відомість обсяг|\bвор\b|дефектн', re.I)
NOT_PRJ = re.compile(r'проект\w* договор|проєкт\w* договор', re.I)


def get(url, data=None, tries=4):
    for i in range(tries):
        try:
            req = urllib.request.Request(url, data=data, headers={'User-Agent': 'estimate-research'})
            with urllib.request.urlopen(req, timeout=60) as r:
                return json.load(r)
        except Exception as e:
            if i == tries - 1:
                raise
            time.sleep(2 * (i + 1))


def search(q, pages):
    out = []
    for p in range(1, pages + 1):
        d = get(SEARCH, urllib.parse.urlencode({'text': q, 'page': p}).encode())
        out += d.get('data', [])
        if len(d.get('data', [])) < 20:
            break
    return out


def all_docs(t):
    res = [('tender', x) for x in t.get('documents') or []]
    for b in t.get('bids') or []:
        res += [('bid', x) for x in (b.get('documents') or []) + (b.get('financialDocuments') or [])]
    for a in t.get('awards') or []:
        res += [('award', x) for x in a.get('documents') or []]
    for c in t.get('contracts') or []:
        res += [('contract', x) for x in c.get('documents') or []]
    return res


def fetch(tid, out):
    path = os.path.join(out, 'tenders', tid + '.json')
    if not os.path.exists(path):
        s = get(SUMMARY.format(tid))
        t = get(TENDER.format(s['id']))['data']
        json.dump(t, open(path, 'w', encoding='utf-8'), ensure_ascii=False)
    t = json.load(open(path, encoding='utf-8'))
    docs = all_docs(t)
    est = [d['title'] for w, d in docs if EST.search(d['title']) and w in ('tender', 'bid', 'contract')]
    prj = [d['title'] for w, d in docs if PRJ.search(d['title']) and not NOT_PRJ.search(d['title']) and w == 'tender']
    arch = [d['title'] for w, d in docs if re.search(r'\.(zip|rar|7z)$', d['title'], re.I) and w == 'tender']
    return {'tenderID': tid, 'status': t.get('status'), 'amount': (t.get('value') or {}).get('amount'),
            'cpv': ((t.get('items') or [{}])[0].get('classification') or {}).get('id'),
            'title': t.get('title', '')[:200], 'n_docs': len(docs), 'n_est': len(est), 'n_prj': len(prj),
            'n_arch': len(arch), 'est': ' | '.join(est[:6]), 'prj': ' | '.join(prj[:6]), 'arch': ' | '.join(arch[:6])}


def main(out, pages, *queries):
    os.makedirs(os.path.join(out, 'tenders'), exist_ok=True)
    ids = {}
    for q in queries or QUERIES:
        for t in search(q, int(pages)):
            ids.setdefault(t['tenderID'], t)
        print(q, len(ids), flush=True)
    rows = []
    with ThreadPoolExecutor(4) as ex:
        for r in ex.map(lambda tid: _safe(tid, out), ids):
            if r:
                rows.append(r)
    rows.sort(key=lambda r: (-(r['n_est'] > 0 and (r['n_prj'] > 0 or r['n_arch'] > 0)), -r['n_est'], -r['n_prj']))
    with open(os.path.join(out, 'scan.csv'), 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]), delimiter=';')
        w.writeheader()
        w.writerows(rows)
    both = sum(1 for r in rows if r['n_est'] and (r['n_prj'] or r['n_arch']))
    print('tenders', len(rows), 'with estimate+project/archive', both)


def _safe(tid, out):
    try:
        return fetch(tid, out)
    except Exception as e:
        print('ERR', tid, e, flush=True)


if __name__ == '__main__':
    main(*sys.argv[1:])
