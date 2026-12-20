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
Also: nat = country totals (all TRs, BLK 7–8 included), trm = market per main TR (country min / max share),
camp = 2W Wing Win campaign per TR from the Campaign system snap file (--camp).
Usage: python3 sale_kpi_convert.py "Sale Score KPI.xlsx" out.json [first_month YYYY-MM] [--camp "Target and Result_Snap file ….xlsx"]
"""
import sys, json, re, time, os
import openpyxl

ARGS = sys.argv[1:]
CAMP = None
if '--camp' in ARGS:
    i = ARGS.index('--camp'); CAMP = ARGS[i + 1]; del ARGS[i:i + 2]
SRC = ARGS[0]
OUT = ARGS[1]
FIRST = ARGS[2] if len(ARGS) > 2 else '2024-01'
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

# country totals and per-main-TR market (before the BLK 1–6 filter)
MK = ('hT', 'mT', 'hAT', 'mAT', 'hFM', 'mFM', 'hMC', 'mMC', 'hPR', 'mPR')
nat, trm = {}, {}
def addarr(o, k, arr):
    o[k] = [a + b for a, b in zip(o.get(k, [0] * len(arr)), arr)]
for tr, f in T.items():
    if not re.fullmatch(r'TR (\d+)(\.\d+)?', tr):
        continue
    sub = '.' in tr
    for k, v in f.items():
        if not isinstance(v, list):
            continue
        is_mkt = k in MK or k.startswith('fr.')
        if is_mkt and not sub:
            addarr(nat, k, v)
        if (k == 'sales' or k.startswith('fs.')) and int(tr.split()[1].split('.')[0]) <= 28:
            addarr(nat, k, v)
        if k in MK and not sub:
            trm.setdefault(tr, {})[k] = [round(x, 1) if x % 1 else int(x) for x in v]
nat = {k: [round(x, 1) if x % 1 else int(x) for x in v] for k, v in nat.items() if any(v)}

# 2W Wing Win campaign (Campaign system snap): per dealer → per TR
camp = None
if CAMP:
    cw = openpyxl.load_workbook(CAMP, read_only=True, data_only=True)
    def rows(name):
        return {r[6]: r for r in cw[name].iter_rows(values_only=True) if isinstance(r[6], (int, float)) and r[4] is not None}
    RS, TG = rows('Result campaign by Code'), rows('Target campaign by Code')
    # closed dealers (closed_dealers.txt next to this script): all their campaign figures count as 0
    CLOSED = set()
    cf = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'closed_dealers.txt')
    if os.path.exists(cf):
        CLOSED = {int(l.split('#')[0]) for l in open(cf, encoding='utf-8') if l.split('#')[0].strip().isdigit()}
    def zero(row, keep):
        return tuple(v if i in keep else (0 if isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith('#')) else v) for i, v in enumerate(row))
    RS = {k: (zero(r, {2, 3, 4, 5, 6}) if k in CLOSED or r[2] in CLOSED else r) for k, r in RS.items()}
    TG = {k: (zero(r, {2, 3, 4, 5, 6}) if k in CLOSED or r[2] in CLOSED else r) for k, r in TG.items()}
    # Excel error cells (#N/A, #VALUE! …) can arrive as large negative codes such as -2146826246 → treated as missing
    BAD = []
    def n(v):
        if isinstance(v, (int, float)) and v >= 0:
            return v
        if isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith('#')):
            BAD.append(v)
        return 0
    import datetime as dt
    m = re.search(r'(\d{1,2})\.(\d{1,2})\.(\d{2})_(\d{2})(\d{2})', os.path.basename(CAMP))
    sd = dt.datetime(int(m[3]) + 1957, int(m[2]), int(m[1]), int(m[4]), int(m[5])) if m else dt.datetime.fromtimestamp(os.path.getmtime(CAMP))
    pace = max(0, min(1, (sd - dt.datetime(2026, 11, 1)) / (dt.datetime(2027, 4, 1) - dt.datetime(2026, 11, 1))))
    # results and targets per dealer code (by Code sheet) → summed into the TR where each dealer sits
    # (an owner's codes can sit in different TRs; the code sheet splits the owner's figures by code, sums match the Owner sheet)
    Z = lambda: {'dealers': 0, 'owners': 0, 'oPass': 0, 'oPassFull': 0, 'reg': 0, 'regT': 0, 'sl': 0, 'slT': 0,
                 'act': 0, 'actT': 0, 'clips': 0, 'clipT': 0, 'tu': {}}
    ct = {}
    for code, r in RS.items():
        g = TG.get(code)
        o = ct.setdefault('TR %g' % r[4], Z())
        o['dealers'] += 0 if (code in CLOSED or r[2] in CLOSED) else 1
        o['reg'] += n(r[10]); o['sl'] += n(r[11]); o['act'] += n(r[12]); o['clips'] += n(r[13])
        if g:
            o['regT'] += n(g[10]); o['slT'] += n(g[11]); o['actT'] += n(g[12]); o['clipT'] += n(g[13])
            # Top-Up per month: DLS vs minimum DLS (110%), NP vs 95% of DLS
            for ym, rs, rr, gs, gr in (('2026-11', 17, 18, 18, 21), ('2026-12', 20, 21, 24, 27)):
                u = o['tu'].setdefault(ym, {'s': 0, 'sMin': 0, 'r': 0, 'rT': 0})
                u['s'] += n(r[rs]); u['r'] += n(r[rr]); u['sMin'] += n(g[gs]); u['rT'] += n(g[gr])
    snap = '%d-%02d-%02d %s:%s' % (int(m[3]) + 1957, int(m[2]), int(m[1]), m[4], m[5]) if m else None
    # campaign pass per Owner (Owner sheets): all 4 conditions met = passes the campaign
    ORS = {r[2]: r for r in cw['Result campaign by Owner'].iter_rows(values_only=True) if isinstance(r[2], (int, float)) and r[4] is not None}
    ORS = {k: r for k, r in ORS.items() if k not in CLOSED}  # closed owners are not counted
    OTG = {r[2]: r for r in cw['Target campaign by Owner'].iter_rows(values_only=True) if isinstance(r[2], (int, float)) and r[4] is not None}
    # campaign pass per Owner (Owner sheet): all 4 conditions met = passes the campaign
    for code, r in ORS.items():
        g = OTG.get(code)
        o = ct.setdefault('TR %g' % r[4], Z())
        o['owners'] += 1
        if not g:
            continue
        # owner cols · results 10 NP, 11 NP Scoopy+Lead125, 12 activities, 13 clips · targets 9, 10, 11, 12
        # NP target is 95% of THS to date; Scoopy+Lead125 vs whole-campaign target × time passed;
        # activities and clips vs the whole-campaign target (dealers request activities and send clips early)
        conds = [(n(r[10]), n(g[9]), 1), (n(r[11]), n(g[10]), pace), (n(r[12]), n(g[11]), 1), (n(r[13]), n(g[12]), 1)]
        if all(a >= b * pc for a, b, pc in conds):
            o['oPass'] += 1
        if all(a >= b for a, b, _ in conds):
            o['oPassFull'] += 1
    camp = {'file': os.path.basename(CAMP), 'snap': snap, 'pace': round(pace, 4), 'errors': len(BAD), 'closed': sorted(CLOSED), 'from': '2026-11', 'to': '2027-03', 'tr': ct}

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
        'models': MODELS, 'tr': keep, 'nat': nat, 'trm': trm}
if camp:
    data['camp'] = camp
json.dump(data, open(OUT, 'w'), separators=(',', ':'))
print(json.dumps({'months': [months[0], months[-1]], 'territories': len(keep), 'country_trs': len(trm), 'last': last,
                  'campaign': camp and {'snap': camp['snap'], 'territories': len(camp['tr']), 'dealers': sum(o['dealers'] for o in camp['tr'].values()), 'owners': sum(o['owners'] for o in camp['tr'].values()), 'owners_pass': sum(o['oPass'] for o in camp['tr'].values())},
                  'bytes': os.path.getsize(OUT)}))
