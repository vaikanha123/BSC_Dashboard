"""
elevate_tracker.py -- Project Elevate (Dec 1 2026 - Jan 31 2027) daily feed + live dashboard.

  plan      : rows to APPEND to the "Project Elevate Tracker" Google Sheet
              (1KxZMyiY1tvUQ35CTLI2hibCK4D6F1t0zZKChQhc3eg4):
                'Auto history'     as of | store | training | MTD value | based on
                'Auto daily bills' date | store | bills
                'Daily calls'      bill date | store | order no.        (NPS stores)
                'Detractor RCA'    survey date | store | order no. | answer (NPS stores)
              Nothing already written (per the state file) is planned again.
  commit    : after every append succeeded, record the planned keys in the state file.
  dashboard : compute today's month-to-date metrics, store them in data/elevate_history.json and
              rebuild elevate.html (revenue earned vs plan, store sales vs target, cohort scoreboard,
              effort from the tracker's log tabs, red flags).

Cohorts and targets live in data/elevate_targets.json (copied from the Elevate Project 2.0 sheet's
Action plan tab). LTR = distinct returning customers this month (projected to the full month) /
the store's lifetime customer base at the start of the month (Store Pulse method); the Nov 2026
base came from the Store Pulse artifact and rolls forward by each month's distinct new customers.

State (keys written + LTR new-customer counts): data/shopify_orders/elevate_tracker_state.json in the
main checkout (git-ignored).

Usage:
  python scripts/elevate_tracker.py plan --sales <MTD csv> [--prev-sales <prev month csv>] --out <plan.json>
  python scripts/elevate_tracker.py commit --plan <plan.json> [--upto N]
  python scripts/elevate_tracker.py dashboard --sales <MTD csv> [--prev-sales <csv>] [--logs <json> ...]
"""
import argparse
import calendar
import datetime as dt
import glob
import json
import os
import re
import sys
import tempfile
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)
MAIN = REPO.split(os.sep + '.claude' + os.sep + 'worktrees')[0]  # main checkout (git-ignored data lives there)
sys.path.insert(0, HERE)
from bsc_common import load_sales_csv  # noqa: E402
import pandas as pd  # noqa: E402

STATE = os.path.join(MAIN, 'data', 'shopify_orders', 'elevate_tracker_state.json')
NPS_RAW = os.path.join(MAIN, 'data', 'shopify_orders', 'nps_raw.json')
TARGETS = os.path.join(REPO, 'data', 'elevate_targets.json')
HISTORY = os.path.join(REPO, 'data', 'elevate_history.json')
BRIEF_T = os.path.join(REPO, 'data', 'briefing_targets.json')
HTML = os.path.join(REPO, 'elevate.html')
START, END = dt.date(2026, 12, 1), dt.date(2027, 1, 31)
FF_SHEET = '1IGzh7GR2GmsJqPAVu6sCHLshi9CG43sxP57CZKpBE20'
TRACKER_URL = 'https://docs.google.com/spreadsheets/d/1KxZMyiY1tvUQ35CTLI2hibCK4D6F1t0zZKChQhc3eg4/edit'
PLAN_URL = 'https://claude.ai/artifact/7rZ1zNPj3sQkCpN4uWmzjq'

SHORT = {  # POS location name -> tracker name
    'Mall of India, Noida': 'Mall of India', 'DLF Midtown - Moti Nagar': 'DLF Midtown', 'Andheri': 'Andheri',
    'Phoenix Marketcity, Whitefield': 'Whitefield', 'Khan Market': 'Khan Market', 'LakeShore Mall': 'LakeShore',
    'Gurugram': 'Gurugram', 'Vegas Dwarka': 'Vegas Dwarka', 'Ambience Vasant Kunj': 'Ambience VK',
    'Select City': 'Select City', 'Phoenix Palassio': 'Palassio', 'Jaipur Store': 'Jaipur',
}
FULL = {v: k for k, v in SHORT.items()}
NOV_BASE = {'Mall of India': 2667, 'DLF Midtown': 326, 'Andheri': 3083, 'Whitefield': 2118, 'Khan Market': 1930,
            'LakeShore': 646, 'Gurugram': 6828, 'Vegas Dwarka': 1023, 'Ambience VK': 1535, 'Select City': 2739,
            'Palassio': 1748, 'Jaipur': 2909}


def load_targets():
    with open(TARGETS, encoding='utf-8') as f:
        return json.load(f)['rows']


def nps_stores():
    return [r['store'] for r in load_targets() if r['cohort'] == 'NPS']


def load_state():
    if os.path.exists(STATE):
        with open(STATE, encoding='utf-8') as f:
            return json.load(f)
    return {'base_start': {'2026-11': NOV_BASE}, 'new': {}, 'history': [], 'bills': [], 'calls': [], 'rca': []}


def save_state(state):
    os.makedirs(os.path.dirname(STATE), exist_ok=True)
    with open(STATE, 'w', encoding='utf-8') as f:
        json.dump(state, f)


def sales(path):
    df = load_sales_csv(path)
    first = str(df['Day'].iloc[0])
    df['Day_str'] = pd.to_datetime(df['Day'].astype(str).str[:10], dayfirst=first[2:3] == '-',
                                   errors='coerce').dt.strftime('%Y-%m-%d')
    df = df[df['POS location name'].isin(SHORT)].copy()
    df['store'] = df['POS location name'].map(SHORT)
    return df


def new_counts(df):
    return {s: int(g.loc[g['Segment'] == 'new', 'Customer ID'].nunique()) for s, g in df.groupby('store')}


def next_month(m):
    y, mo = int(m[:4]), int(m[5:])
    return '%04d-%02d' % (y + mo // 12, mo % 12 + 1)


def ltr_base(state, month):
    first = min(state['base_start'])
    base = dict(state['base_start'][first])
    m = first
    while m < month:
        if m not in state['new']:
            raise SystemExit('STOP: no new-customer count for %s; pass that month\'s sales file as --prev-sales' % m)
        for s in base:
            base[s] += state['new'][m].get(s, 0)
        m = next_month(m)
    return base


def footfall():
    import footfall as ffmod
    url = 'https://docs.google.com/spreadsheets/d/%s/export?format=xlsx' % FF_SHEET
    with urllib.request.urlopen(urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'}), timeout=90) as r:
        body = r.read()
    if not body.startswith(b'PK'):
        raise SystemExit('STOP: footfall sheet download did not return an xlsx')
    fd, path = tempfile.mkstemp(suffix='.xlsx')
    try:
        with os.fdopen(fd, 'wb') as f:
            f.write(body)
        wide, _ = ffmod.load_workbook_ff(path)
    finally:
        os.remove(path)
    wide['store'] = wide['store'].map(SHORT)
    return wide.dropna(subset=['store'])


def load_nps(path, month):
    with open(path, encoding='utf-8') as f:
        raw = json.load(f)
    h = raw['header']
    ix = {k: h.index(k) for k in ['Response date', 'NPS group', 'Counted in NPS', 'Matched order', 'Store', 'Answer']}
    rows = [r for r in raw['rows'] if r[ix['Counted in NPS']] == 'Yes' and str(r[ix['Response date']])[:7] == month
            and r[ix['Store']] in SHORT]
    return raw, ix, rows


def compute(a, state):
    """Month-to-date metrics for every target row, plus the inputs the plan/dashboard need."""
    df = sales(a.sales)
    last = max(df['Day_str'].dropna())
    asof = dt.date.fromisoformat(last)
    month = last[:7]
    state['new'][month] = new_counts(df)
    if a.prev_sales:
        p = sales(a.prev_sales)
        state['new'][max(p['Day_str'].dropna())[:7]] = new_counts(p)
    base = ltr_base(state, month)
    dim = calendar.monthrange(asof.year, asof.month)[1]
    ff = footfall()
    ff = ff[(ff['date'].str[:7] == month) & (ff['date'] <= last)]
    ff = ff[ff['new'].notna() & ((ff['new'].fillna(0) + ff['repeat'].fillna(0)) > 0)]
    raw, ix, nps_rows = load_nps(a.nps_raw, month)
    metrics = []
    for t in load_targets():
        training, s = t['cohort'], t['store']
        g = df[df['store'] == s]
        m = {'cohort': training, 'store': s}
        if training == 'UPT':
            bills = int(g['Order name'].nunique())
            units = float(g['Qty'].sum())
            m.update(value=(units / bills if bills else None), volume=bills, units=units,
                     based='%d bills' % bills)
        elif training == 'Conversion':
            f = ff[ff['store'] == s]
            days = set(f['date'])
            nb = int(g[(g['Segment'] == 'new') & g['Day_str'].isin(days)]['Order name'].nunique())
            fn = float(f['new'].sum())
            m.update(value=(nb / fn if fn else None), volume=fn, new_sales=nb,
                     based='%d new sales / %d new walk-ins' % (nb, fn))
        elif training == 'LTR':
            rep = int(g.loc[g['Segment'] == 'returning', 'Customer ID'].nunique())
            m.update(value=rep * (dim / asof.day) / base[s], volume=base[s], repeat=rep,
                     based='%d repeat customers (x%.2f to month end) / base %d' % (rep, dim / asof.day, base[s]))
        else:
            rs = [r for r in nps_rows if SHORT[r[ix['Store']]] == s]
            pr = sum(r[ix['NPS group']] == 'Promoter' for r in rs)
            de = sum(r[ix['NPS group']] == 'Detractor' for r in rs)
            m.update(value=((pr - de) / len(rs) * 100 if rs else None), volume=len(rs), promoters=pr,
                     detractors=de, based='%d replies: %d promoters, %d detractors' % (len(rs), pr, de))
        metrics.append(m)
    return dict(df=df, last=last, asof=asof, month=month, dim=dim, raw=raw, ix=ix, nps_rows=nps_rows,
                metrics=metrics)


# ---------------------------------------------------------------- plan / commit (Google Sheet feed)
def cmd_plan(a):
    state = load_state()
    c = compute(a, state)
    df, last, month, ix = c['df'], c['last'], c['month'], c['ix']
    in_window = a.force or START <= c['asof'] <= END
    if not in_window:
        print('NOTE: %s is outside the Elevate window (%s to %s); plan will be empty unless --force' % (last, START, END))
    hist = []
    if in_window:
        for m in c['metrics']:
            key = '%s|%s|%s' % (last, m['store'], m['cohort'])
            if m['value'] is not None and key not in state['history']:
                hist.append([last, m['store'], m['cohort'], round(float(m['value']), 4), m['based']])
    bills = []
    for (day, s), g in df.groupby(['Day_str', 'store']):
        key = '%s|%s' % (day, s)
        if (a.force or START.isoformat() <= day <= END.isoformat()) and key not in state['bills']:
            bills.append([day, s, int(g['Order name'].nunique())])
    calls = []
    npss = nps_stores()
    od = df[df['store'].isin(npss)].drop_duplicates('Order name').sort_values(['Day_str', 'store', 'Order name'])
    for _, r in od.iterrows():
        if (a.force or r['Day_str'] >= START.isoformat()) and r['Order name'] not in state['calls'] and not r['UniformOrder']:
            calls.append([r['Day_str'], r['store'], "'" + r['Order name']])
    rca = []
    for r in c['nps_rows']:
        s = SHORT[r[ix['Store']]]
        key = '%s|%s' % (r[ix['Matched order']], r[ix['Response date']])
        if s in npss and r[ix['NPS group']] == 'Detractor' and key not in state['rca'] and \
                (a.force or str(r[ix['Response date']]) >= START.isoformat()):
            rca.append([str(r[ix['Response date']])[:10], s, "'" + str(r[ix['Matched order']]), r[ix['Answer']]])
    keyf = {'history': lambda r: '%s|%s|%s' % (r[0], r[1], r[2]), 'bills': lambda r: '%s|%s' % (r[0], r[1]),
            'calls': lambda r: r[2].lstrip("'"), 'rca': lambda r: '%s|%s' % (r[2].lstrip("'"), r[0])}
    out = []
    for kind, tab, rows in [('history', 'Auto history', hist), ('bills', 'Auto daily bills', bills),
                            ('calls', 'Daily calls', calls), ('rca', 'Detractor RCA', rca)]:
        for i in range(0, len(rows), 200):
            chunk = rows[i:i + 200]
            out.append({'kind': kind, 'tab': tab, 'range': "'%s'!A1" % tab, 'rows': chunk,
                        'keys': [keyf[kind](r) for r in chunk]})
    plan = {'asof': last, 'month': month, 'nps_stamp': c['raw'].get('stamp'), 'appends': out, 'state_new': state['new']}
    with open(a.out, 'w', encoding='utf-8') as f:
        json.dump(plan, f, ensure_ascii=False, indent=1)
    print('as of %s | history %d, bills %d, calls %d, detractors %d rows | %s'
          % (last, len(hist), len(bills), len(calls), len(rca), c['raw'].get('stamp')))
    print('OK -> %s' % a.out)


def cmd_commit(a):
    with open(a.plan, encoding='utf-8') as f:
        plan = json.load(f)
    state = load_state()
    state['new'] = plan['state_new']
    done = plan['appends'] if a.upto is None else plan['appends'][:a.upto]
    added = {}
    for ap in done:
        state[ap['kind']] = state.get(ap['kind'], []) + ap['keys']
        added[ap['kind']] = added.get(ap['kind'], 0) + len(ap['keys'])
    save_state(state)
    print('COMMITTED %d of %d append calls: %s' % (len(done), len(plan['appends']),
                                                   ', '.join('%s +%d' % kv for kv in added.items()) or 'nothing'))


# ---------------------------------------------------------------- dashboard
def earned(t, m, c):
    """Revenue (Rs) earned month to date by moving the metric above its Sep-Nov base."""
    if t['cohort'] == 'NPS' or t['hold'] or m['value'] is None:
        return 0.0
    if t['cohort'] == 'UPT':
        return m['volume'] * (m['value'] - t['base']) * t['unit_value']
    if t['cohort'] == 'Conversion':
        return m['volume'] * (m['value'] - t['base']) * t['unit_value']
    expected_rep = t['base'] * m['volume'] * c['asof'].day / c['dim']   # LTR: repeat customers at the old rate
    return (m['repeat'] - expected_rep) * t['unit_value']


def read_values(path):
    """A Sheets get_values result saved as JSON ({range, values} or wrapped); returns the rows."""
    with open(path, encoding='utf-8') as f:
        obj = json.load(f)

    def find(o):
        if isinstance(o, dict):
            if 'values' in o and isinstance(o['values'], list):
                return o.get('range', ''), o['values']
            for v in o.values():
                r = find(v)
                if r:
                    return r
        if isinstance(o, list):
            for v in o:
                r = find(v)
                if r:
                    return r
        if isinstance(o, str) and o.strip().startswith('{'):
            try:
                return find(json.loads(o))
            except ValueError:
                return None
        return None
    return find(obj) or ('', [])


def pdate(s):
    s = str(s).strip()
    for fmt in ('%d %b %Y', '%Y-%m-%d', '%m/%d/%Y', '%d/%m/%Y'):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def effort(logs, c):
    """Per-store effort this month from the tracker's log tabs (get_values JSON files)."""
    tabs = {}
    for p in logs or []:
        rng, vals = read_values(p)
        name = rng.split('!')[0].strip("'") if rng else ''
        tabs[name] = vals
    if not tabs:
        return None
    m0 = c['asof'].replace(day=1)
    stores = sorted({t['store'] for t in load_targets()})
    out = {s: {} for s in stores}

    def rows(tab):
        v = tabs.get(tab, [])
        return [r for r in v[1:] if len(r) > 1 and r[1] in out] if v and v[0] and 'Store' in ' '.join(v[0]) else \
            [r for r in v if len(r) > 1 and r[1] in out]
    for r in rows('Daily calls'):
        d = pdate(r[0])
        if not d or d < m0:
            continue
        e = out[r[1]]
        e['bills_listed'] = e.get('bills_listed', 0) + 1
        if len(r) > 3 and str(r[3]).strip():
            e['called'] = e.get('called', 0) + 1
        if len(r) > 4 and str(r[4]).strip() == 'Yes':
            e['connected'] = e.get('connected', 0) + 1
    for r in rows('Detractor RCA'):
        d = pdate(r[0])
        if not d or d < m0:
            continue
        e = out[r[1]]
        e['detractors'] = e.get('detractors', 0) + 1
        closed = pdate(r[6]) if len(r) > 6 else None
        if closed and (closed - d).days <= 2:
            e['rca_48h'] = e.get('rca_48h', 0) + 1
        if not closed and (c['asof'] - d).days > 2:
            e['rca_overdue'] = e.get('rca_overdue', 0) + 1
        if len(r) > 7 and str(r[7]).strip() == 'Yes':
            e['store_called'] = e.get('store_called', 0) + 1
    for r in rows('Superfone audit'):
        d = pdate(r[0])
        if not d or d < m0:
            continue
        e = out[r[1]]
        e['audits'] = e.get('audits', 0) + 1
        try:
            sc = float(str(r[4]).strip().rstrip('%'))
            sc = sc / 100 if sc > 1 else sc
            e['audit_sum'] = e.get('audit_sum', 0) + sc
        except (ValueError, IndexError):
            pass
    for r in rows('Training log'):
        e = out[r[1]]
        e['sessions_planned'] = e.get('sessions_planned', 0) + 1
        held = pdate(r[4]) if len(r) > 4 else None
        if held:
            e['sessions_held'] = e.get('sessions_held', 0) + 1
    return out


def store_sales(c):
    df, month, last = c['df'], c['month'], c['last']
    targets = {}
    if os.path.exists(BRIEF_T):
        with open(BRIEF_T, encoding='utf-8') as f:
            bt = json.load(f).get(month, {})
        for full, short in SHORT.items():
            day = (bt.get(full) or {}).get('store') or {}
            if day:
                targets[short] = (sum(v for d, v in day.items() if d <= last), sum(day.values()))
    out = []
    for s in sorted(FULL):
        rev = float(df.loc[df['store'] == s, 'Revenue'].sum())
        t = targets.get(s)
        out.append({'store': s, 'revenue': round(rev), 'target_to_date': round(t[0]) if t else None,
                    'target_month': round(t[1]) if t else None})
    return out


def cmd_dashboard(a):
    state = load_state()
    c = compute(a, state)
    save_state(state)  # keeps the LTR new-customer counts current
    tg = {(t['store'], t['cohort']): t for t in load_targets()}
    hist = {}
    if os.path.exists(HISTORY):
        with open(HISTORY, encoding='utf-8') as f:
            hist = json.load(f)
    snap = []
    for m in c['metrics']:
        t = tg[(m['store'], m['cohort'])]
        snap.append({'store': m['store'], 'cohort': m['cohort'],
                     'value': None if m['value'] is None else round(float(m['value']), 5),
                     'earned': round(earned(t, m, c)), 'based': m['based']})
    in_window = START <= c['asof'] <= END  # --force only previews; history keeps real window days only
    if in_window:
        hist[c['last']] = snap
        hist = dict(sorted(hist.items()))
        with open(HISTORY, 'w', encoding='utf-8') as f:
            json.dump(hist, f, indent=0)
    data = {'asof': c['last'], 'month': c['month'], 'days_elapsed': c['asof'].day, 'days_in_month': c['dim'],
            'generated': dt.datetime.now().strftime('%Y-%m-%d %H:%M'), 'live': in_window,
            'window': [START.isoformat(), END.isoformat()], 'nps_stamp': c['raw'].get('stamp'),
            'targets': load_targets(), 'today': snap, 'history': hist,
            'sales': store_sales(c), 'effort': effort(a.logs, c),
            'links': {'tracker': TRACKER_URL, 'plan': PLAN_URL}}
    with open(HTML, encoding='utf-8') as f:
        html = f.read()
    new, n = re.subn(r'const ELEVATE_DATA = .*?;\n', lambda _: 'const ELEVATE_DATA = %s;\n'
                     % json.dumps(data, ensure_ascii=False, separators=(',', ':')), html, count=1, flags=re.S)
    if n != 1:
        raise SystemExit('STOP: ELEVATE_DATA placeholder not found in elevate.html')
    with open(HTML, 'w', encoding='utf-8') as f:
        f.write(new)
    tot = sum(s['earned'] for s in snap)
    print('dashboard as of %s (%s) | earned this month Rs%.1fL | effort %s | sales targets %s'
          % (c['last'], 'live' if in_window else 'preview, not saved to history', tot / 1e5,
             'yes' if data['effort'] else 'no logs', sum(1 for s in data['sales'] if s['target_month'])))
    print('OK -> elevate.html')


def main():
    p = argparse.ArgumentParser()
    sub = p.add_subparsers(dest='cmd', required=True)
    for name, fn in (('plan', cmd_plan), ('dashboard', cmd_dashboard)):
        s = sub.add_parser(name)
        s.add_argument('--sales', required=True)
        s.add_argument('--prev-sales')
        s.add_argument('--nps-raw', default=NPS_RAW)
        s.add_argument('--force', action='store_true', help='ignore the Dec 1 - Jan 31 window (testing)')
        if name == 'plan':
            s.add_argument('--out', required=True)
        else:
            s.add_argument('--logs', nargs='*', help='get_values JSON files of the tracker log tabs')
        s.set_defaults(fn=fn)
    s = sub.add_parser('commit')
    s.add_argument('--plan', required=True)
    s.add_argument('--upto', type=int)
    s.set_defaults(fn=cmd_commit)
    a = p.parse_args()
    a.fn(a)


if __name__ == '__main__':
    main()
