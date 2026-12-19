#!/usr/bin/env python3
"""SALE CHART & KPI — convert Honda Control's "Sale Score KPI.xlsx" into sale_kpi_auto.json.

Sheets used (pivot snapshots refreshed by Honda Control):
  THS     APSALES QTY   (stock received by dealers)  · DEALER SUB TR × SERIES × year/month
  DLS     DLRSALES QTY  (dealer sales / sell-out)    · DEALER SUB TR × SERIES × year/month
  Market  registrations · TR NO × MAIN CATEGORY × POSITION PRD × BRAND × SERIES × year/month
  Tiktok  clips per dealer per month (also gives the number of dealers per TR = network size)

Output per territory ("TR 1" … "TR 28.8") and month, arrays aligned with "months":
  recv, sales, hT/mT (Honda / market, all categories), hAT/mAT, hFM/mFM,
  hMC/mMC (MODERN CLASSIC AT), hPR/mPR (PREMIUM AT + HIGH PREMIUM AT),
  fv.<model> / fs.<model> / fr.<model> (received / sold / registered of a model), tiktok, net
Market data exists per main TR only; TR 28.x get TR 28's market split by their share of DLS sales.
Usage: python3 sale_kpi_convert.py "Sale Score KPI.xlsx" out.json [first_month YYYY-MM]
"""
import sys, json, re, time, os
import openpyxl

SRC = sys.argv[1]
OUT = sys.argv[2]
FIRST = sys.argv[3] if len(sys.argv) > 3 else '2024-01'
# exact series name (letters+digits, lower case) -> model key; THS/DLS and Market use slightly different names
ALIAS = {'scoopyi': 'scoopy', 'scoopy': 'scoopy', 'lead125': 'lead125', 'pcx160': 'pcx160', 'pcx': 'pcx160',
         'adv160': 'adv160', 'adv': 'adv160', 'click160': 'click160', 'click125': 'click125', 'adv350': 'adv350',
         'forza': 'forza350', 'forza350': 'forza350', 'giorno': 'giorno', 'giornoplus': 'giorno',
         'wave110i': 'wave110i', 'wave125i': 'wave125i'}
MODELS = sorted(set(ALIAS.values()))
TH_MONTH = {'มกราคม': 1, 'กุมภาพันธ์': 2, 'มีนาคม': 3, 'เมษายน': 4, 'พฤษภาคม': 5, 'มิถุนายน': 6, 'กรกฎาคม': 7,
            'สิงหาคม': 8, 'กันยายน': 9, 'ตุลาคม': 10, 'พฤศจิกายน': 11, 'ธันวาคม': 12}
norm = lambda s: re.sub(r'[^a-z0-9]', '', str(s or '').lower())


def model_of(series):
    return ALIAS.get(norm(series))


wb = openpyxl.load_workbook(SRC, read_only=True, data_only=True)


def pivot(name, hy, hm, first, keycols):
    rows = list(wb[name].iter_rows(values_only=True))
    years, months = rows[hy - 1], rows[hm - 1]
    cols, y = [], None
    for j, (a, b) in enumerate(zip(years, months)):
        if a not in (None, ''):
            y = str(a)
        if b and str(b).startswith('M') and y and y.isdigit():
            cols.append((j, f"{y}-{str(b)[1:]}"))
    out = []
    for r in rows[first - 1:]:
        k = tuple(r[c] if c < len(r) else None for c in keycols)
        if all(x is None for x in k) or any(str(x) == 'Grand Total' for x in k if x is not None):
            continue
        out.append((k, {ym: r[j] for j, ym in cols if j < len(r) and isinstance(r[j], (int, float)) and r[j]}))
    return out


ths = pivot('THS', 14, 15, 16, [2, 3])
dls = pivot('DLS', 14, 15, 16, [2, 3])
mkt = pivot('Market', 9, 10, 11, [1, 2, 3, 4, 5])

allm = sorted({ym for _, v in ths + dls + mkt for ym in v})
months = [m for m in allm if m >= FIRST]
mi = {m: i for i, m in enumerate(months)}
N = len(months)


def tr_of_sub(s):  # '01.0' -> 'TR 1', '28.3' -> 'TR 28.3'
    a, b = str(s).split('.') if '.' in str(s) else (str(s), '0')
    return f"TR {int(a)}" + (f".{b}" if b != '0' else '')


T = {}


def slot(tr):
    if tr not in T:
        T[tr] = {}
    return T[tr]


def add(tr, field, ym, v):
    if ym not in mi:
        return
    a = slot(tr).setdefault(field, [0] * N)
    a[mi[ym]] += v


for name, src in (('recv', ths), ('sales', dls)):
    for (sub, series), vals in src:
        if not sub:
            continue
        tr = tr_of_sub(sub)
        m = model_of(series)
        for ym, v in vals.items():
            add(tr, name, ym, v)
            if m:
                add(tr, ('fs.' if name == 'sales' else 'fv.') + m, ym, v)

for (trno, cat, pos, brand, series), vals in mkt:
    if not trno:
        continue
    tr = f"TR {int(str(trno))}"
    honda = str(brand).upper() == 'HONDA'
    m = model_of(series) if honda else None
    keys = ['T']
    if cat == 'AT':
        keys.append('AT')
    if cat == 'FM':
        keys.append('FM')
    if pos == 'MODERN CLASSIC AT':
        keys.append('MC')
    if pos in ('PREMIUM AT', 'HIGH PREMIUM AT'):
        keys.append('PR')
    for ym, v in vals.items():
        for k in keys:
            add(tr, 'm' + k, ym, v)
            if honda:
                add(tr, 'h' + k, ym, v)
        if m:
            add(tr, 'fr.' + m, ym, v)

# Tiktok: clips per TR per month + number of dealers per TR (network)
net = {}
try:
    rows = list(wb['Tiktok'].iter_rows(values_only=True))
    hdr = rows[8]
    mcol = []  # (col, month) for "<n>-<month> Total" columns
    yr = int(months[-1][:4]) if months else time.localtime().tm_year
    for j, h in enumerate(hdr):
        s = str(h or '')
        if s.endswith('Total') and '-' in s:
            th = s.split('-', 1)[1].replace(' Total', '').strip()
            if th in TH_MONTH:
                mcol.append((j, f"{yr}-{TH_MONTH[th]:02d}"))
    dealers = {}
    for r in rows[10:]:
        if not r or not r[1] or not r[2]:
            continue
        tr = f"TR {int(float(str(r[1])))}"
        dealers.setdefault(tr, set()).add(str(r[2]))
        for j, ym in mcol:
            v = r[j] if j < len(r) else None
            if isinstance(v, (int, float)) and v:
                add(tr, 'tiktok', ym, v)
    net = {tr: len(s) for tr, s in dealers.items()}
except KeyError:
    pass

# split TR 28 (market, tiktok, network) over TR 28.x by DLS share in the whole window
subs = sorted(t for t in T if t.startswith('TR 28.'))
if subs and 'TR 28' in T:
    tot = {s: sum(T[s].get('sales', [0])) for s in subs}
    S = sum(tot.values()) or 1
    base = T['TR 28']
    for s in subs:
        w = tot[s] / S
        for f, arr in base.items():
            if f in ('recv', 'sales') or f.startswith('fs.') or f.startswith('fv.'):
                continue
            T[s][f] = [round(x * w, 2) for x in arr]
        if 'TR 28' in net:
            net[s] = max(1, round(net['TR 28'] * w))

for tr, n in net.items():
    slot(tr)['net'] = n

# keep TR 1–28 + 28.x only (BLK 1–6), drop all-zero arrays, round
keep = {}
for tr, f in T.items():
    if not re.fullmatch(r'TR (\d+)(\.\d+)?', tr):
        continue
    n = int(tr.split()[1].split('.')[0])
    if n > 28:
        continue
    if tr == 'TR 28' and subs:
        continue
    o = {}
    for k, v in f.items():
        if isinstance(v, list):
            if any(v):
                o[k] = [round(x, 1) if x % 1 else int(x) for x in v]
        else:
            o[k] = v
    keep[tr] = o

last = {k: max((months[i] for t in keep.values() for i, x in enumerate(t.get(k, [])) if x), default=None)
        for k in ('sales', 'recv', 'mT', 'tiktok')}
data = {'v': 1, 'built': int(time.time() * 1000), 'source': os.path.basename(SRC),
        'sourceTime': int(os.path.getmtime(SRC) * 1000), 'months': months, 'last': last,
        'models': MODELS, 'tr': keep}
json.dump(data, open(OUT, 'w'), separators=(',', ':'))
print(json.dumps({'months': [months[0], months[-1]], 'territories': len(keep), 'last': last, 'bytes': os.path.getsize(OUT)}))
