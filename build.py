#!/usr/bin/env python3
"""Читает .xlsx «Ежедневный отчёт таргет, лиды, продажи» и пишет data.json для сайта.
Использование: python3 build.py путь/к/файлу.xlsx [data.json] [--meta meta.json]

--meta: выгрузка Meta Ads (кабинет «реклама - 1», act_1433466157947458) — JSON-список строк
  {date, campaignName, cost (USD), impressions, clicks, messagingConversationsStarted}.
  Ею дополняются дни, которых ещё нет на листе «Таргет», и пустые «Показы»/«Клики».
  Значения, внесённые в таблицу вручную, не перезаписываются. Сегодняшний день
  (по Алматы) не берётся: он ещё не закончился.
Только стандартная библиотека Python."""
import json, re, sys, zipfile, datetime
from xml.etree import ElementTree as ET

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
DROP = {'Комментарий'}  # имена клиентов на сайт не выводим
USD_KZT = 473  # курс, по которому команда переводит расход Meta в тенге (сверено с листом «Таргет»)
ALMATY = datetime.timezone(datetime.timedelta(hours=5))


def col_num(ref):
    n = 0
    for ch in re.match(r'[A-Z]+', ref).group(0):
        n = n * 26 + ord(ch) - 64
    return n - 1


def to_date(v):
    if isinstance(v, (int, float)):
        return (datetime.date(1899, 12, 30) + datetime.timedelta(days=round(v))).isoformat()
    s = str(v).strip()
    m = re.match(r'(\d{4})-(\d{2})-(\d{2})', s)
    if m:
        return '-'.join(m.groups())
    m = re.match(r'(\d{1,2})\.(\d{1,2})\.(\d{4})', s)
    if m:
        return f'{m[3]}-{int(m[2]):02d}-{int(m[1]):02d}'
    return None


def read_sheet(z, name):
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    rid = next((s.get(REL) for s in wb.iter('{%s}sheet' % NS['m']) if s.get('name', '').strip() == name), None)
    if not rid:
        raise SystemExit(f'В файле нет листа «{name}»')
    target = next(r.get('Target') for r in rels if r.get('Id') == rid)
    path = target.lstrip('/') if target.startswith('/') else 'xl/' + target
    ss = []
    if 'xl/sharedStrings.xml' in z.namelist():
        for si in ET.fromstring(z.read('xl/sharedStrings.xml')).findall('m:si', NS):
            ss.append(''.join(t.text or '' for t in si.iter('{%s}t' % NS['m'])))
    grid = {}
    for c in ET.fromstring(z.read(path)).iter('{%s}c' % NS['m']):
        ref = c.get('r'); t = c.get('t'); v = c.find('m:v', NS)
        v = v.text if v is not None else None
        if t == 's' and v is not None: val = ss[int(v)]
        elif t == 'inlineStr': val = ''.join(x.text or '' for x in c.iter('{%s}t' % NS['m']))
        elif t in ('str', 'e'): val = v
        elif t == 'b': val = v == '1'
        elif v not in (None, ''): val = float(v); val = int(val) if val.is_integer() else val
        else: val = None
        grid.setdefault(int(re.search(r'\d+', ref).group(0)) - 1, {})[col_num(ref)] = val
    head = {c: str(h).strip() for c, h in grid.get(0, {}).items() if h not in (None, '') and str(h).strip() not in DROP}
    if 'Дата' not in head.values():
        raise SystemExit(f'На листе «{name}» нет столбца «Дата»')
    rows = []
    for r in sorted(k for k in grid if k > 0):
        o = {h: grid[r].get(c) for c, h in head.items()}
        d = to_date(o['Дата']) if o.get('Дата') not in (None, '') else None
        if not d:
            continue
        o['Дата'] = d
        rows.append(o)
    return rows


def num(v):
    try:
        return float(v or 0)
    except (TypeError, ValueError):
        return 0.0


def merge_meta(target, meta_rows):
    today = datetime.datetime.now(ALMATY).date().isoformat()
    days = {}
    for r in meta_rows:
        d = str(r.get('date', ''))[:10]
        if not re.match(r'\d{4}-\d{2}-\d{2}$', d) or d >= today:
            continue
        o = days.setdefault(d, {'cost': 0.0, 'imp': 0, 'clk': 0, 'conv': 0, 'camps': []})
        o['cost'] += num(r.get('cost')); o['imp'] += int(num(r.get('impressions')))
        o['clk'] += int(num(r.get('clicks'))); o['conv'] += int(num(r.get('messagingConversationsStarted')))
        name = r.get('campaignName')
        if name and num(r.get('cost')) > 0 and name not in o['camps']:
            o['camps'].append(name)
    by = {r['Дата']: r for r in target}
    for d, o in sorted(days.items()):
        r = by.get(d)
        if r is None:
            if not (o['cost'] or o['conv']):
                continue
            r = {'Дата': d, 'Расход на рекламу, ₸': round(o['cost'] * USD_KZT), 'Лиды (заявки), шт': o['conv'],
                 'Целевые лиды, шт': None, 'Показы': o['imp'], 'Клики': o['clk'],
                 'Кампания / комментарий': ', '.join(o['camps']) or None, 'Источник': 'Meta Ads'}
            target.append(r)
            continue
        for k, v in (('Показы', o['imp']), ('Клики', o['clk'])):
            if r.get(k) in (None, '') and v:
                r[k] = v
    target.sort(key=lambda r: r['Дата'])


def main():
    args = sys.argv[1:]
    meta_path = None
    if '--meta' in args:
        i = args.index('--meta'); meta_path = args[i + 1]; del args[i:i + 2]
    src = args[0]
    out = args[1] if len(args) > 1 else 'data.json'
    with zipfile.ZipFile(src) as z:
        data = {
            'updatedAt': datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds'),
            'target': read_sheet(z, 'Таргет'),
            'sales': read_sheet(z, 'Продажи'),
        }
    if meta_path:
        with open(meta_path, encoding='utf-8') as f:
            meta = json.load(f)
        merge_meta(data['target'], meta['rows'] if isinstance(meta, dict) else meta)
    data['salesThrough'] = max((r['Дата'] for r in data['sales']), default=None)
    try:
        with open(out, encoding='utf-8') as f:
            old = json.load(f)
        if old.get('target') == data['target'] and old.get('sales') == data['sales']:
            print('Данные не изменились, data.json не трогаю')
            return
    except (OSError, ValueError):
        pass
    with open(out, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    print(f"OK: Таргет {len(data['target'])} строк, Продажи {len(data['sales'])} строк -> {out}")


if __name__ == '__main__':
    main()
