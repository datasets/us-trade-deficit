#!/usr/bin/env python3
"""US trade in goods and services, every month since 1992, from the US Census Bureau and the Bureau of Economic Analysis.

pip install openpyxl==3.1.5
python3 scripts/build.py            fetch, save in archive/, build data/
python3 scripts/build.py --offline  rebuild from archive/
Then python3 scripts/guard.py ... (see .github/workflows/update.yml) compares with the published version.
"""
import csv, datetime, io, re, sys, time, urllib.request
from pathlib import Path
import openpyxl
ROOT = Path(__file__).resolve().parent.parent
URL = 'https://www.census.gov/foreign-trade/statistics/historical/exhibit_history.xlsx'
RAW = ROOT / 'archive' / 'exhibit_history.xlsx'
COLS = ['balance', 'goods_balance', 'services_balance', 'exports', 'goods_exports', 'services_exports', 'imports', 'goods_imports', 'services_imports']
MONTHS = 'January February March April May June July August September October November December'.split()
live = '--offline' not in sys.argv
if live:
    req = urllib.request.Request(URL, headers={'User-Agent': 'DataHub (+https://datahub.io)'})
    for i in range(5):
        try: raw = urllib.request.urlopen(req, timeout=180).read(); break
        except OSError:
            if i == 4: raise
            time.sleep(15 * (i + 1))
    if not RAW.exists() or RAW.read_bytes() != raw: RAW.write_bytes(raw)
book = openpyxl.load_workbook(io.BytesIO(RAW.read_bytes()), read_only=True, data_only=True)
t = [[(c.strip() if isinstance(c, str) else c) for c in r[:10]] for r in book.worksheets[0].iter_rows(values_only=True)]
assert str(t[0][0]).startswith('U.S. International Trade in Goods and Services') and str(t[1][0]).startswith('In millions of dollars. Seasonally adjusted'), ('title or unit changed', t[0][0], t[1][0])
assert [t[2][i] for i in (2, 5, 8)] == ['Balance', 'Exports', 'Imports'] and t[3][1:10] == ['Total', 'Goods (1)', 'Services'] * 3, ('columns changed', t[2], t[3])
year, rows, totals = None, [], {}
for r in t[4:]:
    p = re.sub(r'\s*\([RP]\)$', '', str(r[0] or '').strip())   # a month may be marked revised or preliminary
    if p[:4].isdigit(): year = int(p[:4]); assert year not in totals, ('year twice', year); continue
    v = r[1:10]
    if p.startswith('Jan. - Dec'): totals[year] = v
    elif p[:3] in {m[:3] for m in MONTHS} and p not in MONTHS and '-' not in p:   # 'Jan. - Oct.' is a subtotal
        raise SystemExit(f'month label not understood: {p}')
    elif p in MONTHS:
        if all(x is None for x in v): continue
        assert all(isinstance(x, (int, float)) for x in v), ('blank or text', year, p, v)
        rows.append({'month': f'{year}-{MONTHS.index(p) + 1:02d}-01', **{f'{c}_musd': int(round(x)) for c, x in zip(COLS, v)}})
ms = [r['month'] for r in rows]; num = lambda m: int(m[:4]) * 12 + int(m[5:7])
assert len(rows) >= 418 and ms[0] == '1992-01-01' and all(num(b) - num(a) == 1 for a, b in zip(ms, ms[1:])), ('short file, or a month missing or out of order', len(rows))
if live: assert (datetime.date.today() - datetime.date.fromisoformat(ms[-1])).days <= 150, ('source has stopped', ms[-1])
for r in rows:
    g = lambda c: r[f'{c}_musd']
    for a in ('exports', 'imports', 'balance'): assert abs(g(a) - g(f'goods_{a}') - g(f'services_{a}')) <= 2, ('goods and services do not add up', r)
    for a in ('', 'goods_', 'services_'): assert abs(g(a + 'balance') - g(a + 'exports') + g(a + 'imports')) <= 2, ('balance is not exports less imports', r)
    assert 30_000 < g('exports') < 900_000 and 30_000 < g('imports') < 1_200_000, ('implausible', r)
for y, v in totals.items():
    these = [r for r in rows if r['month'][:4] == str(y)]
    if len(these) == 12:
        for c, x in zip(COLS, v): assert abs(sum(r[f'{c}_musd'] for r in these) - x) <= 12, ('months do not add up to the year', y, c)
with open(ROOT / 'data' / 'monthly.csv', 'w', newline='') as h:
    w = csv.DictWriter(h, list(rows[0]), lineterminator='\n'); w.writeheader(); w.writerows(rows)
print(len(rows), 'months to', ms[-1], rows[-1])
