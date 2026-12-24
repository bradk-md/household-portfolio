#!/usr/bin/env python3
"""Run at each refresh, after paydates.json is updated.
Records the shares held at each ex-date ("held": {account: shares}) on every declared entry whose
ex-date has passed, so calendar.html pays on the shares owned at the cutoff, not today's count.
Usage: python3 -I cutoff_shares.py paydates.json SNAPSHOT_DIR YYYY-MM-DD(today)
Snapshots are the docs/snapshots/data-YYYY-MM-DD.json files (include today's new one).
To be paid you must own the shares before the ex-date. When the snapshots on either side of an
ex-date disagree, the entry is printed as CHECK: confirm the trade date, then set "held" by hand.
Entries that already have "held" are never changed."""
import json, os, re, sys
pay, folder, today = sys.argv[1:4]
snaps = {}
for f in sorted(os.listdir(folder)):
    m = re.fullmatch(r'data-(\d{4}-\d\d-\d\d)\.json', f)
    if m: snaps[m.group(1)] = json.load(open(os.path.join(folder, f)))['holdings']
days = sorted(snaps)
if not days or days[-1] < today: sys.exit("Today's snapshot is missing from " + folder)
def held(day, t):
    out = {}
    for h in snaps[day]:
        if h['ticker'] == t: out[h['acct']] = round(out.get(h['acct'], 0) + h['shares'], 4)
    return out
P = json.load(open(pay)); n = 0
for t, rows in P['declared'].items():
    for e in rows:
        if 'held' in e or not e.get('ex') or e['ex'] > today: continue
        before = [d for d in days if d < e['ex']]; after = [d for d in days if d >= e['ex']]
        if not before or not after: print('SKIP', t, e['ex'], 'no snapshot on both sides'); continue
        a, b, now = held(before[-1], t), held(after[0], t), held(days[-1], t)
        accts = set(a) | set(b) | set(now)
        a, b = ({k: x.get(k, 0) for k in sorted(accts)} for x in (a, b))
        if a != b: print('CHECK', t, 'ex', e['ex'], before[-1], a, '|', after[0], b); continue
        e['held'] = b; n += 1
        if any(b[k] != now.get(k, 0) for k in b): print('cutoff differs from today:', t, 'ex', e['ex'], 'pay', e['pay'], b, 'now', now)
json.dump(P, open(pay, 'w'), indent=1, ensure_ascii=False)
print(n, 'entries updated')
