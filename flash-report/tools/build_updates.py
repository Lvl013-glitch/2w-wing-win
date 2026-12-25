#!/usr/bin/env python3
"""Flash Report: build flash-report/updates.json from "Share by date" workbooks (Linux/any OS port of build_updates.ps1).

python3 -I build_updates.py --kit <"Auto build" folder> --out <repo>/flash-report/updates.json [--dry-run] <xlsx> [<xlsx> ...]
Reads every workbook given (newest Snap and "Share by date V2.xlsx"), uses cut-offs whose label is of the current block's
month, and takes the workbook with the latest cut-off. The key is read from <kit>/ukey.txt and is never printed.
--out is also read first: items already published are kept. Exit: 0 written, 3 nothing new, 2 check failed, 1 error.
"""
import argparse, base64, datetime as dt, json, os, re, sys
import openpyxl
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

BR = ['market', 'honda', 'yamaha', 'vespa', 'zontes']
MON = {m: i + 1 for i, m in enumerate('Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec'.split())}
b64 = base64.b64decode


def load(path, sheet, cal, notes):
    ws = openpyxl.load_workbook(path, data_only=True)[sheet]
    val = lambda c, r: ws[f'{c}{r}'].value
    blocks = []
    for r in range(1, ws.max_row + 1):
        m = re.fullmatch(r"\s*([A-Z][a-z]{2})'(\d{2})\s*", str(val('X', r) or ''))
        if m and m[1] in MON:
            blocks.append((2000 + int(m[2]), MON[m[1]], -r, str(val('X', r)).strip()))
    if not blocks:
        raise SystemExit(f'{path}: no month block in column X')
    y, mo, nr, label = max(blocks)
    row, ym = -nr, f'{y}-{mo:02d}'
    c = next((x for x in cal['rows'] if x['ym'] == ym), None)
    if not c:
        raise SystemExit(f'working-day calendar has no row for {ym}')
    hol = {int(m[1]) for p in str(c.get('holiday_dates') or '').split(';') if (m := re.match(r'\s*(\d+)', p))}
    wd_to = lambda d: sum(1 for i in range(1, d + 1) if dt.date(y, mo, i).weekday() < 5 and i not in hol)

    def block(lc, vc):
        o = {}
        for r in range(row + 1, row + 7):
            n = str(val(lc, r) or '').strip().lower()
            if n in BR:
                v = val(vc, r)
                o[n] = round(v) if isinstance(v, (int, float)) else None
        return o
    cuts, bad = [], []
    for lc, vc in (('I', 'J'), ('N', 'O'), ('S', 'T')):
        lab = str(val(lc, row) or '').strip()
        m = re.fullmatch(r"1-(\d{1,2})\s+([A-Z][a-z]{2}'\d{2})", lab)
        v = block(lc, vc)
        if not v.get('market'):
            continue
        if not m or m[2] != label:
            notes.append(f'{os.path.basename(path)}: skipped column {vc}, label "{lab}" is not of {label}')
            continue
        day = int(m[1])
        wd = wd_to(day)
        s = re.search(r'(\d+)\s*Working', str(val(lc, row + 6) or ''))
        if s and int(s[1]) != wd:
            bad.append(f'{lab}: sheet says {s[1]} WD, calendar says {wd}')
        cuts.append(dict(label=lab, day=day, wd=wd, v=v, final=False))
    v = block('X', 'Y')
    if v.get('market'):
        last = (dt.date(y + mo // 12, mo % 12 + 1, 1) - dt.timedelta(1)).day
        cuts.append(dict(label=label + ' (month)', day=last, wd=int(c['working_days']), v=v, final=True))
    prev = None
    for c2 in cuts:
        for b in BR:
            if c2['v'].get(b) is None or c2['v'][b] < 0:
                bad.append(f"{c2['label']}: {b} missing or negative")
        if any(c2['v'].get(b) is None for b in BR):
            continue
        if sum(c2['v'][b] for b in BR[1:]) > c2['v']['market']:
            bad.append(f"{c2['label']}: brands add up to more than the market")
        if prev:
            bad += [f"{c2['label']}: {b} {c2['v'][b]} lower than {prev['label']} {prev['v'][b]}" for b in BR if c2['v'][b] < prev['v'][b]]
        prev = c2
    return dict(path=path, ym=ym, label=label, wdm=int(c['working_days']), cuts=cuts, bad=bad)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--kit', required=True); ap.add_argument('--out', required=True)
    ap.add_argument('--dry-run', action='store_true'); ap.add_argument('files', nargs='+')
    a = ap.parse_args()
    rd = lambda n: open(os.path.join(a.kit, n), encoding='utf-8-sig').read()
    cfg, cal = json.loads(rd('config.json')), json.loads(rd('thai_gov_working_days.json'))
    key = b64(rd(cfg['ukey_file']).strip())
    if len(key) != 32:
        sys.exit('update key is not 32 bytes')
    notes = []
    src = [load(f, cfg['sheet'], cal, notes) for f in a.files]
    print('\n'.join('NOTE ' + n for n in notes))
    best = max(src, key=lambda s: (s['ym'], max([c['day'] + c['final'] for c in s['cuts']], default=0)))
    if not best['cuts']:
        print('No valid cut-off of the current month in any workbook.'); return 3
    print('Source:', os.path.basename(best['path']), best['label'])
    for c in best['cuts']:
        v = c['v']
        print(c['label'], f"WD {c['wd']}", {**v, 'other': (v['market'] or 0) - sum(v.get(b) or 0 for b in BR[1:]), 'honda%': round(100 * (v.get('honda') or 0) / v['market'], 1)})
    if best['bad']:
        print('\n'.join('CHECK ' + b for b in best['bad'])); print('Nothing written.'); return 2
    items = []
    if os.path.exists(a.out):  # if the published file cannot be read, stop: never overwrite it
        box = json.load(open(a.out, encoding='utf-8'))
        items = json.loads(AESGCM(key).decrypt(b64(box['iv']), b64(box['data']), None))
    base = int(cfg['baseline'].get(best['ym'], 0))
    now = dt.datetime.now(dt.timezone(dt.timedelta(hours=7))).strftime('%Y-%m-%dT%H:%M:%S+07:00')
    core = lambda i: {k: x for k, x in i.items() if k not in ('at', 'by')}
    changed = 0
    for c in best['cuts']:
        if not c['final'] and c['day'] <= base:
            continue
        it = dict(ym=best['ym'], label=best['label'], wd_cal=best['wdm'])
        if c['final']:
            it['final'] = True
        it['cut'] = dict(wd=c['wd'], day=c['day'], **{b: c['v'][b] for b in ('market', 'honda', 'yamaha', 'zontes', 'vespa')})
        same = lambda i: i['ym'] == it['ym'] and i['cut']['wd'] == c['wd'] and bool(i.get('final')) == c['final']
        if any(same(i) and core(i) == it for i in items):
            continue
        items = [i for i in items if not same(i)] + [dict(it, at=now, by=cfg.get('by', 'auto-build'))]
        changed += 1
        print('NEW', c['label'])
    if not changed:
        print(f'Nothing new (dashboard has {best["ym"]} up to day {base} built in).'); return 3
    raw, iv = json.dumps(items, ensure_ascii=False).encode(), os.urandom(12)
    data = AESGCM(key).encrypt(iv, raw, None)
    assert AESGCM(key).decrypt(iv, data, None) == raw
    if a.dry_run:
        print('Dry run: not written.'); return 0
    json.dump(dict(v=1, updated=now, iv=base64.b64encode(iv).decode(), data=base64.b64encode(data).decode()), open(a.out, 'w'))
    print(f'Written, {len(items)} item(s).'); return 0


if __name__ == '__main__':
    sys.exit(main())
