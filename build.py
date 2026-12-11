#!/usr/bin/env python3
"""ActivTrak productivity dashboard: ActivTrak "Activity Log" CSV exports -> one protected page + one data slice per Dept Head.

Inputs (downloaded by fetch_kit.py into ./inputs):
  inputs/access.xlsx     Dashboard Access.xlsx (sheet Views: Dept Head name + emails; sheet Master access)
  inputs/team.xlsx       "team list.xlsx": column A = ActivTrak e-mail, column B = team label (the people who are expected to be tracked)
  inputs/emp.xlsx        "Danh sach nhan vien*.xlsx" (shared employee list, sheet Main sheet): used to find each person's Dept Head from the reporting chain
  inputs/log/<key>.csv   every ActivTrak "Activity Log ....csv" export (overlapping exports are fine: identical rows are counted once)

The raw logs are never published: only per-person, per-day numbers (and, for the "full" version, merged time segments, top apps and sites).
A Dept Head gets only the people in his / her reporting chain. Master emails get everybody.
DEPT_HEAD_DETAIL=full|summary (GitHub variable, default summary) decides what Dept Heads see; master always gets the full data and can preview the summary version.
"""
import argparse, collections, csv, datetime as dt, glob, json, os, re, sys, unicodedata
from urllib.parse import urlparse
HERE = os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0, HERE)
import openpyxl
import build_kit as k

ICT = dt.timezone(dt.timedelta(hours=7))
STATES = ['Productive Active', 'Productive Passive', 'Unproductive Active', 'Unproductive Passive', 'Undefined Active', 'Undefined Passive']


def norm(s):
    s = unicodedata.normalize('NFKD', str(s or '')).encode('ascii', 'ignore').decode().lower()
    return re.sub(r'[^a-z ]+', ' ', s).split()


def flip(n):
    n = re.sub(r'\s+', ' ', str(n or '')).strip()
    if ',' in n:
        last, first = [x.strip() for x in n.split(',', 1)]
        if first: return f'{first} {last}'
    return n


_ENG = {}
def eng(n):
    n = re.sub(r'\s+', ' ', str(n or '')).strip()
    return _ENG.get(n.lower()) or flip(n)


def read_roster(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    it = wb['Main sheet'].iter_rows(values_only=True); hdr = [str(h or '').strip() for h in next(it)]
    ix = {h: i for i, h in enumerate(hdr)}; out = {}
    for r in it:
        if not r or not r[0]: continue
        g = lambda c: (lambda v: '' if v.startswith('#') or v.lower() == 'none' else v)(str(r[ix[c]]).strip()) if c in ix and ix[c] < len(r) and r[ix[c]] not in (None, '') else ''
        if g('Employee Name') and g('English Name'): _ENG[re.sub(r'\s+', ' ', g('Employee Name')).lower()] = flip(g('English Name'))
        out[str(r[0]).strip().lstrip('0')] = dict(name=flip(g('English Name')), legal=g('Employee Name'), sup=g('Supervisor Name'), email=g('Email').lower(), status=g('Status') or 'Active')
    return out


def read_team(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True); out = []
    for r in wb.active.iter_rows(values_only=True):
        if r and r[0] and '@' in str(r[0]): out.append((str(r[0]).strip().lower(), str(r[1] or '').strip()))
    return out


def site_of(url):
    url = (url or '').strip()
    if not url: return ''
    try:
        h = (urlparse(url if re.match(r'^[a-z]+://', url, re.I) else 'https://' + url).hostname or '').lower()
    except ValueError: return ''
    h = re.sub(r'^www\.', '', h)
    return h if '.' in h else ''


def read_logs(files):
    """-> rows (email, start datetime in ICT, seconds, state, app, site); same rule as the old page: user time zone first, then the account time zone; 'Repetitive Activity Detected' rows are dropped; exact duplicates counted once."""
    seen, rows = set(), []
    for f in files:
        with open(f, encoding='utf-8-sig', errors='replace', newline='') as fh:
            for r in csv.DictReader(fh):
                u = (r.get('User') or '').strip().lower()
                if not u: continue
                title = r.get('Titlebar') or ''; app = r.get('Description') or r.get('Executable') or ''
                if re.search('Repetitive Activity Detected', title + ' ' + app, re.I): continue
                raw = r.get('Date/Time in user time zone') or r.get('Date/Time in account time zone')
                try: t = dt.datetime.fromisoformat(raw).astimezone(ICT)
                except Exception: continue
                try: sec = int(float(r.get('Duration') or 0))
                except ValueError: sec = 0
                st = r.get('Productivity') or 'Undefined Active'
                key = (u, t, sec, st, app, title, r.get('Url') or '')
                if key in seen: continue
                seen.add(key); rows.append((u, t, sec, st, app.strip(), site_of(r.get('Url'))))
    return rows


def bucket(st): return 0 if st.startswith('Productive') else 1 if st.startswith('Unproductive') else 2


def aggregate(rows):
    """-> days {(email, date): [P, U, N, activeSec, prodActiveSec, startMin, endMin]}, segs, apps, sites"""
    days = {}; segs = []; apps = collections.Counter(); sites = collections.Counter()
    for u, t, sec, st, app, site in rows:
        d = t.date().isoformat(); day0 = dt.datetime.combine(t.date(), dt.time(0), ICT)
        z = days.setdefault((u, d), [0, 0, 0, 0, 0, None, None]); b = bucket(st); z[b] += sec
        if st.endswith('Active'):
            z[3] += sec; z[4] += sec if b == 0 else 0
            s = (t - day0).total_seconds() / 60; e = s + sec / 60
            if 0 <= s < 1440: z[5] = s if z[5] is None else min(z[5], s)
            if 0 <= e < 2880: z[6] = e if z[6] is None else max(z[6], e)
            if app: apps[(u, d, app, b)] += sec
            if site: sites[(u, d, site, b)] += sec
    # merged segments for the 24-hour timeline: same productivity bucket, gaps of at most one minute, inside one day
    last = {}
    for u, t, sec, st, app, site in sorted(rows, key=lambda x: (x[0], x[1])):
        d = t.date().isoformat(); day0 = dt.datetime.combine(t.date(), dt.time(0), ICT)
        s = (t - day0).total_seconds() / 60; e = s + sec / 60; b = bucket(st); key = (u, d); L = last.get(key)
        if L and L[2] == b and s - L[1] <= 1: L[1] = max(L[1], e)
        else:
            L = [s, e, b, STATES.index(st) if st in STATES else 4, app]; last[key] = L; segs.append((u, d, L))
    return days, segs, apps, sites


def chain_head_fn(roster, head_of_legal):
    lk = lambda s: re.sub(r'\s+', ' ', str(s or '')).strip().lower()
    by_legal = {lk(r['legal']): r for r in roster.values() if r['legal']}
    def chain_head(r):
        seen = set()
        while r and lk(r['legal']) not in seen:
            seen.add(lk(r['legal']))
            if lk(r['legal']) in head_of_legal: return head_of_legal[lk(r['legal'])]
            r = by_legal.get(lk(r['sup']))
        return None
    return chain_head, by_legal, lk


def main():
    ap = argparse.ArgumentParser(); ap.add_argument('--out', default='site'); ap.add_argument('--api', default='api')
    ap.add_argument('--frame-ancestors', default='https://*.sharepoint.com'); a = ap.parse_args()
    views, master = k.read_access('inputs/access.xlsx')
    detail = (os.environ.get('DEPT_HEAD_DETAIL') or 'summary').strip().lower()
    if detail not in ('full', 'summary'): detail = 'summary'
    roster = read_roster('inputs/emp.xlsx'); team = read_team('inputs/team.xlsx')
    rows = read_logs(sorted(glob.glob('inputs/log/*.csv')))
    if not rows: raise SystemExit('no ActivTrak activity log found')
    print(f'{len(rows)} activity rows, {len({r[0] for r in rows})} users, {min(r[1] for r in rows).date()} .. {max(r[1] for r in rows).date()}')
    days, segs, apps, sites = aggregate(rows)

    # Dept Head of each person: reporting chain from the employee list (matched by e-mail)
    slts = {r['sup'] for r in roster.values()} | {r['legal'] for r in roster.values()}
    by_tokens = {}
    for r in roster.values():
        for n in (r['name'], r['legal']):
            if n: by_tokens.setdefault(frozenset(norm(n)), r)
    head_of_legal = {}
    for v in views:
        r = by_tokens.get(frozenset(norm(v['name'])))
        if r: head_of_legal[re.sub(r'\s+', ' ', r['legal']).strip().lower()] = v['name']
        else: print(f"::warning::View '{v['name']}' was not found in the employee list.")
    chain_head, by_legal, lk = chain_head_fn(roster, head_of_legal)
    by_email = {r['email']: r for r in roster.values() if r['email']}

    team_of = dict(team); users = []; idx = {}
    for em in [t[0] for t in team] + sorted({u for u, _ in days} - set(team_of)):
        if em in idx: continue
        r = by_email.get(em); head = chain_head(r) if r else None
        name = r['name'] if r and r['name'] else flip(em.split('@')[0].replace('.', ', ', 1)) if False else em.split('@')[0]
        idx[em] = len(users)
        users.append({'key': em, 'name': name, 'team': team_of.get(em, 'Unmapped'), 'head': head or '', 'mgr': eng(r['sup']) if r else ''})
    miss = [u['key'] for u in users if not u['head']]
    if miss: print('no Dept Head found (master only):', miss)

    def pack(sel, full):
        ids = {i for i, u in enumerate(users) if sel(u)}; remap = {old: new for new, old in enumerate(sorted(ids))}
        U = [users[i] for i in sorted(ids)]
        P = {'USERS': U, 'DAYS': [[remap[idx[e]], d, z[0], z[1], z[2], z[3], z[4], None if z[5] is None else round(z[5], 1), None if z[6] is None else round(z[6], 1)]
                                  for (e, d), z in sorted(days.items()) if e in idx and idx[e] in ids],
             'MODE': 'full' if full else 'summary', 'META': {'updated': dt.date.today().strftime('%d %b %Y').lstrip('0'), 'from': min(d for _, d in days), 'to': max(d for _, d in days)}}
        if full:
            appn, siten = {}, {}
            ai = lambda x: appn.setdefault(x, len(appn)); si = lambda x: siten.setdefault(x, len(siten))
            P['SEG'] = [[remap[idx[e]], d, round(L[0], 1), round(L[1], 1), L[3], ai(L[4]) if L[4] else -1] for e, d, L in segs if e in idx and idx[e] in ids]
            P['APPS'] = [[remap[idx[e]], d, ai(ap_), b, s] for (e, d, ap_, b), s in sorted(apps.items()) if e in idx and idx[e] in ids]
            P['SITES'] = [[remap[idx[e]], d, si(st_), b, s] for (e, d, st_, b), s in sorted(sites.items()) if e in idx and idx[e] in ids]
            P['APPN'] = list(appn); P['SITEN'] = list(siten)
        return P

    payloads = {'master': dict(pack(lambda u: True, True), CAN_TOGGLE=True)}
    for v in views:
        payloads[k.slug(v['name'])] = pack(lambda u, n=v['name']: u['head'] == n, detail == 'full')
    k.publish(os.path.join(HERE, 'index.html'), a.out, a.api, payloads, views, master, json.load(open('inputs/auth.json')),
              os.path.join(HERE, 'api_src'), a.frame_ancestors)
    print('Dept Head version:', detail, '|', {n: len(p['USERS']) for n, p in payloads.items()},
          '| payload sizes (KB):', {n: os.path.getsize(os.path.join(a.api, 'data', n + '.json')) // 1024 for n in payloads})


if __name__ == '__main__':
    main()
