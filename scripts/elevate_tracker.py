"""
elevate_tracker.py -- Project Elevate (Dec 1 2026 - Jan 31 2027) daily feed + live dashboard.

  plan      : rows to APPEND to the "Project Elevate Tracker" Google Sheet
              (1KxZMyiY1tvUQ35CTLI2hibCK4D6F1t0zZKChQhc3eg4):
                'Auto history'     as of | store | training | MTD value | based on
                'Auto daily bills' date | store | bills
                'Daily calls'      bill date | store | order no.        (NPS stores)
                'Detractor RCA'    survey date | store | order no. | answer (NPS stores)
              Nothing already written (per the state file) is planned again.
              Also plans 'stylist_view': the whole 'Stylist view' tab (clear, then write), one block per
              Elevate store -- store total, then each stylist's MTD vs their own Sep-Nov monthly average.
  stylist-base : build data/elevate_stylist_base.json (Sep-Nov per stylist per store) from the
              full-month sales files; run once (the baseline is fixed).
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
                                             [--calling <Superfone 'Overall Dashboard' get_values json>]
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
    if os.path.exists(STYLIST_BASE):
        plan['stylist_view'] = stylist_view(c, a)
        print('stylist view: %d rows for the %r tab' % (len(plan['stylist_view']['values']), STYLIST_TAB))
    else:
        print('NOTE: no %s -- run the stylist-base command; stylist view skipped' % STYLIST_BASE)
    with open(a.out, 'w', encoding='utf-8') as f:
        json.dump(plan, f, ensure_ascii=False, indent=1)
    print('as of %s | history %d, bills %d, calls %d, detractors %d rows | %s'
          % (last, len(hist), len(bills), len(calls), len(rca), c['raw'].get('stamp')))
    print('OK -> %s' % a.out)


# ---------------------------------------------------------------- stylist view (overwritten tab)
STYLIST_BASE = os.path.join(REPO, 'data', 'elevate_stylist_base.json')
STYLIST_TAB = 'Stylist view'
NO_STYLIST = '(no stylist tagged)'


def stylist_stats(df):
    """{store: {stylist key (lower case): {name, bills, units, revenue, new_bills, repeat}}} -- product lines only
    (shipping lines never carry a stylist and would count as zero-value untagged bills), uniform orders out.
    load_sales_csv already keeps order rows only (returns dropped)."""
    g = df[~df['UniformOrder'] & (df['Line type'].astype(str).str.lower() == 'product')].copy()
    g['Sty'] = g['Assisting staff member name'].fillna('').astype(str).str.strip()
    out = {}
    for (s, st), x in g.groupby(['store', 'Sty']):
        k = st.lower() or NO_STYLIST
        out.setdefault(s, {})[k] = dict(
            name=st or NO_STYLIST, bills=int(x['Order name'].nunique()), units=float(x['Qty'].sum()),
            revenue=float(x['Revenue'].sum()), new_bills=int(x.loc[x['Segment'] == 'new', 'Order name'].nunique()),
            repeat=int(x.loc[x['Segment'] == 'returning', 'Customer ID'].nunique()))
    return out


def cmd_stylist_base(a):
    """Sep-Nov per-stylist baseline (per month the stylist billed in), cached in data/elevate_stylist_base.json."""
    months = {}
    for path in a.sales:
        df = sales(path)
        months[max(df['Day_str'].dropna())[:7]] = stylist_stats(df)
    base = {}
    for m, stores in sorted(months.items()):
        for s, sty in stores.items():
            for k, v in sty.items():
                b = base.setdefault(s, {}).setdefault(k, dict(name=v['name'], months=0, bills=0, units=0.0,
                                                              revenue=0.0, new_bills=0, repeat=0))
                b['name'] = v['name']
                b['last'] = m
                b['months'] += 1
                for f in ('bills', 'units', 'revenue', 'new_bills', 'repeat'):
                    b[f] += v[f]
    with open(STYLIST_BASE, 'w', encoding='utf-8') as f:
        json.dump({'months': sorted(months), 'note': 'Sep-Nov 2026 per stylist per Elevate store; months = months '
                   'with at least one bill there (monthly averages divide by it). Uniform orders left out.',
                   'stores': base}, f, ensure_ascii=False, indent=0)
    print('OK -> %s (%s; %d stores, %d stylist rows)' % (STYLIST_BASE, ', '.join(sorted(months)), len(base),
                                                       sum(len(v) for v in base.values())))


def stylist_view(c, a):
    """Rows for the 'Stylist view' tab: per Elevate store a store-total row, then each stylist, December MTD
    vs the stylist's own Sep-Nov monthly average, on the levers that store is trained on."""
    with open(STYLIST_BASE, encoding='utf-8') as f:
        base = json.load(f)['stores']
    df, asof, dim = c['df'], c['asof'], c['dim']
    scale = dim / asof.day
    cur = stylist_stats(df)
    tg = {}
    for t in load_targets():
        tg.setdefault(t['store'], {})[t['cohort']] = t
    # NPS replies this month, matched to the stylist on the order (this month's and last month's orders)
    o2s = {}
    frames = [df] + ([sales(a.prev_sales)] if a.prev_sales else [])
    for d in frames:
        for o, s in d.drop_duplicates('Order name')[['Order name', 'Assisting staff member name']].values:
            o2s.setdefault(str(o), (str(s).strip().lower() if isinstance(s, str) and s.strip() else NO_STYLIST))
    nps = {}
    ix = c['ix']
    for r in c['nps_rows']:
        s, k = SHORT[r[ix['Store']]], o2s.get(str(r[ix['Matched order']]), NO_STYLIST)
        n = nps.setdefault(s, {}).setdefault(k, [0, 0, 0])
        n[0] += 1
        n[1] += r[ix['NPS group']] == 'Promoter'
        n[2] += r[ix['NPS group']] == 'Detractor'

    def pace(mtd, b):
        if not b or not b.get('months'):
            return None
        avg = b['__f'] / b['months']
        return round(mtd * scale / avg - 1, 4) if avg else None

    order = ['NPS', 'LTR', 'UPT', 'Conversion']
    rows = []
    for s in sorted(FULL, key=lambda x: (-len(tg.get(x, {})), x)):
        levers = [l for l in order if l in tg.get(s, {})]
        lever_txt = ', '.join(l + (' (already above target)' if tg[s][l]['hold'] else '') for l in levers) or 'No action'
        upt_t = tg[s]['UPT']['dec'] if 'UPT' in tg.get(s, {}) else None
        live = {l for l in levers if not tg[s][l]['hold']}
        cs, bs, ns = cur.get(s, {}), base.get(s, {}), nps.get(s, {})
        last_base = max((v.get('last', '') for v in bs.values()), default='')
        keys = set(cs) | {k for k, v in bs.items() if v.get('last') == last_base and k != NO_STYLIST}
        keys = sorted(keys, key=lambda k: (-cs.get(k, {}).get('revenue', 0), -bs.get(k, {}).get('revenue', 0), k))

        def line(label, m, b, n, is_total):
            bills, units, rev = m.get('bills', 0), m.get('units', 0), m.get('revenue', 0)
            upt = round(units / bills, 2) if bills else None
            b_upt = round(b['units'] / b['bills'], 2) if b.get('bills') else None
            if is_total and upt_t:
                b_upt = round(tg[s]['UPT']['base'], 2)
            nb_p = pace(m.get('new_bills', 0), dict(b, __f=b.get('new_bills', 0))) if b else None
            rp_p = pace(m.get('repeat', 0), dict(b, __f=b.get('repeat', 0))) if b else None
            n_rep = n[0] if n else 0
            n_val = round((n[1] - n[2]) / n[0] * 100) if n and n[0] else None
            watch = []
            if not is_total and label != NO_STYLIST:
                if 'UPT' in live and bills >= 3 and upt is not None and upt_t and upt < upt_t and \
                        (b_upt is None or upt < b_upt):
                    watch.append('UPT %.2f below target %.2f%s' % (upt, upt_t, '' if b_upt is None else ' and own %.2f' % b_upt))
                paced = asof.day >= 7 and bills > 0
                if 'Conversion' in live and paced and nb_p is not None and nb_p < -0.25 and b.get('new_bills', 0) / b['months'] >= 3:
                    watch.append('new-customer bills %d%% behind own pace' % round(-nb_p * 100))
                if 'LTR' in live and paced and rp_p is not None and rp_p < -0.25 and b.get('repeat', 0) / b['months'] >= 3:
                    watch.append('repeat customers %d%% behind own pace' % round(-rp_p * 100))
                if 'NPS' in live and n and n[2]:
                    watch.append('%d NPS detractor%s' % (n[2], '' if n[2] == 1 else 's'))
                if not bills and b and asof.day >= 5:
                    watch.append('no bills yet this month')
            return [s if is_total else '', label, lever_txt if is_total else '', bills, round(rev),
                    round(rev / bills) if bills else None, upt, b_upt, round(upt_t, 2) if is_total and upt_t else None,
                    m.get('new_bills', 0), nb_p, m.get('repeat', 0), rp_p, n_rep, n_val, '; '.join(watch)]

        tot = {f: sum(v[f] for v in cs.values()) for f in ('bills', 'units', 'revenue', 'new_bills', 'repeat')}
        tot_b = {f: sum(v[f] for v in bs.values()) for f in ('bills', 'units', 'revenue', 'new_bills', 'repeat')}
        tot_b['months'] = 3 if bs else 0
        tot_n = [sum(v[i] for v in ns.values()) for i in range(3)] if ns else None
        rows.append(line('STORE TOTAL', tot, tot_b, tot_n, True))
        for k in keys:
            m, b = cs.get(k, {}), bs.get(k, {})
            rows.append(line(m.get('name') or b.get('name') or k, m, b, ns.get(k), False))
        rows.append([''] * 16)
    head = [['Stylist view: December MTD through %s (day %d of %d), rewritten every day by the Elevate feed. '
             'Do not type in this tab.' % (asof.strftime('%d %b %Y'), asof.day, dim)] + [''] * 15,
            ['Each stylist against their own Sep-Nov monthly average at that store. "Pace" = month-to-date '
             'scaled to the full month, vs that average (+10% = on course for 10% more than usual). Watch only '
             'flags the levers the store is being trained on (levers the store was already above target on are not flagged); pace flags start on day 7. '
             'Product lines only (shipping lines and returns left out), so store bills and UPT can differ a little from Auto history. '
             'Store conversion '
             'needs walk-ins, which are not logged per stylist, so new-customer bills stand in for it. Early in '
             'the month the pace figures swing a lot.'] + [''] * 15,
            [''] * 16,
            ['Store', 'Stylist', 'Store levers', 'Bills MTD', 'Revenue MTD', 'AOV MTD', 'UPT MTD', 'UPT Sep-Nov',
             'UPT target (Dec)', 'New-customer bills MTD', 'New bills: pace vs Sep-Nov', 'Repeat customers MTD',
             'Repeat: pace vs Sep-Nov', 'NPS replies (month)', 'NPS (month)', 'Watch']]
    vals = [[('' if v is None else v) for v in r] for r in head + rows]
    return {'tab': STYLIST_TAB, 'range': "'%s'!A1" % STYLIST_TAB, 'clear': "'%s'!A1:Z1000" % STYLIST_TAB,
            'values': vals}


def stylist_rows(c, a):
    """The 'Stylist view' rows as dicts for elevate.html (None when the baseline file is missing)."""
    if not os.path.exists(STYLIST_BASE):
        return None
    vals = stylist_view(c, a)['values'][4:]
    keys = ['store', 'name', 'levers', 'bills', 'revenue', 'aov', 'upt', 'upt_base', 'upt_target', 'new_bills',
            'new_pace', 'repeat', 'rep_pace', 'nps_n', 'nps', 'watch']
    rows, store = [], None
    for v in vals:
        if not any(x != '' for x in v):
            continue
        r = {k: (None if x == '' else x) for k, x in zip(keys, v)}
        store = r['store'] or store
        r['store'], r['total'] = store, r['name'] == 'STORE TOTAL'
        rows.append(r)
    # Daily ranking within each store: revenue month to date through the latest day (yesterday on a normal
    # run), best first; untagged sales are not ranked. prev_rank = the same ranking one day earlier.
    def ranks(stats):
        out = {}
        for s, sty in stats.items():
            named = sorted(((v['revenue'], k) for k, v in sty.items() if k != NO_STYLIST and v['bills'] > 0), reverse=True)
            out[s] = {k: i + 1 for i, (_, k) in enumerate(named)}
        return out
    df, last = c['df'], c['last']
    now_r = ranks(stylist_stats(df))
    prev_df = df[df['Day_str'] < last]
    prev_r = ranks(stylist_stats(prev_df)) if len(prev_df) else {}
    for r in rows:
        k = (r['name'] or '').strip().lower()
        if not r['total']:
            r['rank'] = now_r.get(r['store'], {}).get(k)
            r['prev_rank'] = prev_r.get(r['store'], {}).get(k)
    return {'rows': rows, 'asof': last, 'prev_day': max(prev_df['Day_str']) if len(prev_df) else None}


def cmd_shots(a):
    """PNG of each lever's ranked scoreboard (elevate.html?lever=X) for the WhatsApp group posts."""
    import subprocess
    import time
    from build_region_mtd import BROWSERS
    from PIL import Image
    browser = next((b for b in BROWSERS if os.path.exists(b)), None)
    if not browser:
        raise SystemExit('STOP: no Edge/Chrome found')
    with open(HTML, encoding='utf-8') as f:
        data = json.loads(re.search(r'const ELEVATE_DATA = (.*?);\n', f.read(), re.S).group(1))
    os.makedirs(a.outdir, exist_ok=True)
    for lever in a.levers:
        rows = [m for m in data['today'] if m['cohort'] == lever]
        if not rows:
            raise SystemExit('STOP: unknown lever %s' % lever)
        if all(m['value'] is None for m in rows) and not a.force:
            print('SKIP %s: no values this month' % lever)
            continue
        png = os.path.abspath(os.path.join(a.outdir, 'Elevate-%s-%s.png' % (lever, data['asof'])))
        if os.path.exists(png):
            os.remove(png)
        url = 'file:///' + HTML.replace(os.sep, '/') + '?lever=' + lever
        with tempfile.TemporaryDirectory() as prof:
            subprocess.run([browser, '--headless=new', '--disable-gpu', '--hide-scrollbars', '--force-device-scale-factor=2',
                            '--user-data-dir=' + prof, '--window-size=1100,%d' % (600 + 110 * len(rows)),
                            '--virtual-time-budget=4000', '--screenshot=' + png, url], capture_output=True, timeout=120)
            for _ in range(60):
                if os.path.exists(png) and os.path.getsize(png) > 0:
                    time.sleep(2)
                    break
                time.sleep(1)
        if not os.path.exists(png):
            raise SystemExit('STOP: screenshot not written for %s' % lever)
        im = Image.open(png).convert('RGB')
        bg, (w, h) = im.getpixel((w0 := 2, im.height - 2)), im.size
        px = im.load()
        bottom = h - 1
        while bottom > 100 and all(px[x, bottom] == bg for x in range(0, w, 7)):
            bottom -= 1
        im.crop((0, 0, w, min(h, bottom + 24))).save(png)
        print('OK %s -> %s (%d stores)' % (lever, png, len(rows)))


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
    s = re.sub(r'^(\d{1,2})(st|nd|rd|th)\b', r'\1', str(s).strip(), flags=re.I)   # '4th Dec 2026'
    for fmt in ('%d %b %Y', '%d %B %Y', '%Y-%m-%d', '%m/%d/%Y', '%d/%m/%Y'):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def effort(logs, c):
    """Input work this month from the tracker's log tabs (get_values JSON files).
    Returns {'stores': {store: counters}, 'training': [session rows]} or None without logs."""
    tabs = {}
    for p in logs or []:
        rng, vals = read_values(p)
        name = rng.split('!')[0].strip("'") if rng else ''
        tabs[name] = vals
    if not tabs:
        return None
    m0, asof = c['asof'].replace(day=1), c['asof']
    stores = sorted({t['store'] for t in load_targets()})
    out = {s: {} for s in stores}

    def rows(tab):
        v = tabs.get(tab, [])
        return [r for r in v if len(r) > 1 and r[1] in out]

    def cell(r, j):
        return str(r[j]).strip() if len(r) > j else ''

    def inc(e, k, n=1):
        e[k] = e.get(k, 0) + n
    for r in rows('Daily calls'):
        d = pdate(r[0])
        if not d or d < m0:
            continue
        e = out[r[1]]
        due = (asof - d).days >= 3          # customers are called 2-3 days after the bill
        inc(e, 'bills_listed')
        if due:
            inc(e, 'bills_due')
        if cell(r, 3) or cell(r, 4) in ('Yes', 'No'):   # outcome filled without a call date still counts
            inc(e, 'called')
            if due:
                inc(e, 'called_due')
        if cell(r, 4) == 'Yes':
            inc(e, 'connected')
    for r in rows('Detractor RCA'):
        d = pdate(r[0])
        if not d or d < m0:
            continue
        e = out[r[1]]
        inc(e, 'detractors')
        closed = pdate(cell(r, 6))
        if closed and (closed - d).days <= 2:
            inc(e, 'rca_48h')
        if not closed and (asof - d).days > 2:
            inc(e, 'rca_overdue')
        if cell(r, 7):
            inc(e, 'store_checked')
        if cell(r, 7) == 'Yes':
            inc(e, 'store_called')
    for r in rows('Superfone audit'):
        d = pdate(r[0])
        if not d or d < m0:
            continue
        e = out[r[1]]
        inc(e, 'audits')
        try:
            sc = float(cell(r, 4).rstrip('%'))
            sc = sc / 100 if sc > 1 else sc
            inc(e, 'audit_sum', sc)
            inc(e, 'audit_scored')
            if sc < 0.6:
                inc(e, 'audit_low')
        except ValueError:
            pass
        if cell(r, 5) == 'Yes':
            inc(e, 'appts')
        if cell(r, 6) == 'Yes':
            inc(e, 'clips')
    training = []
    # columns by header: 'Held on' or 'Held on (Intervention n)', 'Scheduled (Intervention n)', 'Stylists trained', 'Test score %'
    hdr = [str(x).strip().lower() for x in (tabs.get('Training log') or [[]])[0]]
    held_c = [j for j, x in enumerate(hdr) if x.startswith('held on')]
    sched_c = [j for j, x in enumerate(hdr) if x.startswith('scheduled')]
    trained_c = next((j for j, x in enumerate(hdr) if x.startswith('stylists trained')), None)
    score_c = next((j for j, x in enumerate(hdr) if x.startswith('test score')), None)
    today = dt.date.today()
    for r in rows('Training log'):
        dates = sorted({d for d in (pdate(cell(r, j)) for j in held_c) if d})
        held = [d for d in dates if d <= today]
        nxt = sorted({d for d in (pdate(cell(r, j)) for j in sched_c) if d} | {d for d in dates if d > today})
        planned = pdate(cell(r, 3)) or (nxt[0] if nxt else None)
        score = None
        try:
            score = float(cell(r, score_c).rstrip('%')) if score_c is not None else None
            score = score / 100 if score is not None and score > 1 else score
        except ValueError:
            pass
        training.append({'cohort': cell(r, 0), 'store': r[1], 'session': cell(r, 2),
                         'planned': planned.isoformat() if planned else (cell(r, 3) or 'TBD'),
                         'held': held[-1].isoformat() if held else None,
                         'held_all': [d.isoformat() for d in held], 'next': [d.isoformat() for d in nxt],
                         'trained': cell(r, trained_c) if trained_c is not None else '', 'score': score})
    return {'stores': out, 'training': training}


CALL_NAME = {  # Superfone team name -> tracker name
    'Mall of India': 'Mall of India', 'DLF Midtown': 'DLF Midtown', 'Andheri': 'Andheri',
    'Phoenix Marketcity, Whitefield': 'Whitefield', 'Khan Market': 'Khan Market',
    'Lakeshore mall, Kukatpally': 'LakeShore', 'Gurugram': 'Gurugram', 'Vegas Mall': 'Vegas Dwarka',
    'Ambience Vasnt Kunj': 'Ambience VK', 'Ambience Vasant Kunj': 'Ambience VK', 'Select City Mall': 'Select City',
    'Phoenix Lucknow': 'Palassio', 'Jaipur': 'Jaipur',
}


def calling(path):
    """Store calling from the Superfone sheet's 'Overall Dashboard' tab (get_values JSON)."""
    if not path:
        return None
    _, vals = read_values(path)
    hdr = next((i for i, r in enumerate(vals) if 'Sales Calling MTD' in r), None)
    if hdr is None:
        print('WARN: calling sheet has no "Sales Calling MTD" header -- skipped')
        return None
    cols = {h: j for j, h in enumerate(vals[hdr]) if h}

    def num(r, h):
        j = cols.get(h)
        s = str(r[j]).replace(',', '').strip().rstrip('%') if j is not None and j < len(r) else ''
        try:
            return float(s)
        except ValueError:
            return None
    upto = ''
    for r in vals[:hdr]:
        for j, x in enumerate(r):
            if str(x).startswith('Data up to') and j + 1 < len(r):
                upto = r[j + 1]
    stores, net = {}, None
    for r in vals[hdr + 1:]:
        if not r or len(r) < 5:
            continue
        rec = {'missed': num(r, 'Unique Missed'), 'called_back': num(r, 'Called back'),
               'outgoing': num(r, 'Outgoing calls (all)'), 'answered': num(r, 'Outgoing answered'),
               'sales_called': num(r, 'Sales Calling MTD'), 'sales_list': num(r, 'Sales Calling Target')}
        name = str(r[0]).strip()
        if name == 'All stores':
            net = rec
        elif name in CALL_NAME:
            stores[CALL_NAME[name]] = rec
    missing = sorted(set(FULL) - set(stores))
    if missing:
        print('WARN: calling sheet has no row for %s' % ', '.join(missing))
    return {'upto': upto, 'stores': stores, 'network': net}


COHORT_WORD = {'ltr': 'LTR', 'nps': 'NPS', 'upt': 'UPT', 'conv': 'Conversion', 'conversion': 'Conversion'}


def training_calendar(path):
    """Martin's 'Training calendar & updates' sheet, one month tab (get_values JSON):
    rows [_, '4th December', day, topics (one per line), status]. Returns the Elevate events:
    cohort sessions ('Project Elevate <> Cohort - UPT & Conv', '(Status check)') and PKT days."""
    if not path:
        return None
    rng, vals = read_values(path)
    tab = rng.split('!')[0].strip("'")
    try:
        month = dt.datetime.strptime(tab, '%B %Y').date()
    except ValueError:
        print('WARN: calendar tab %r is not "<Month> <Year>" -- skipped' % tab)
        return None
    events = []
    for r in vals:
        if len(r) < 4:
            continue
        m = re.match(r'\s*(\d{1,2})(st|nd|rd|th)?\s+%s' % month.strftime('%B'), str(r[1]), re.I)
        if not m:
            continue                                   # header, blank or a date range such as leave
        day = month.replace(day=int(m.group(1)))
        status = str(r[4]).strip() if len(r) > 4 else ''
        pkt = []
        for line in str(r[3]).split('\n'):
            line = line.strip(' -\t')
            e = re.match(r'Project Elevate\s*<>\s*Cohort\s*-\s*(.+)$', line, re.I)
            if e:
                what = e.group(1)
                check = 'status check' in what.lower()
                cohorts = sorted({COHORT_WORD[w.lower()] for w in re.findall(r'[A-Za-z]+', what) if w.lower() in COHORT_WORD})
                for co in cohorts:
                    events.append({'date': day.isoformat(), 'cohort': co, 'kind': 'status check' if check else 'session',
                                   'status': status, 'text': line})
            elif re.match(r'PKT\b', line, re.I):
                pkt.append(line)
        if pkt:
            events.append({'date': day.isoformat(), 'cohort': 'UPT', 'kind': 'PKT', 'status': status, 'text': ', '.join(pkt)})
    return {'tab': tab, 'events': events}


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
            'sales': store_sales(c), 'effort': effort(a.logs, c), 'calling': calling(a.calling), 'calendar': training_calendar(a.calendar), 'stylists': stylist_rows(c, a),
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
            s.add_argument('--calling', help="get_values JSON of the Superfone sheet's 'Overall Dashboard' tab")
            s.add_argument('--calendar', help="get_values JSON of the month tab of Martin's 'Training calendar & updates' sheet")
        s.set_defaults(fn=fn)
    s = sub.add_parser('stylist-base')
    s.add_argument('--sales', nargs='+', required=True, help='full-month sales CSVs for the baseline months (Sep-Nov)')
    s.set_defaults(fn=cmd_stylist_base)
    s = sub.add_parser('shots')
    s.add_argument('--levers', nargs='+', default=['LTR', 'UPT', 'Conversion'])
    s.add_argument('--outdir', required=True)
    s.add_argument('--force', action='store_true', help='render a lever even when it has no values yet')
    s.set_defaults(fn=cmd_shots)
    s = sub.add_parser('commit')
    s.add_argument('--plan', required=True)
    s.add_argument('--upto', type=int)
    s.set_defaults(fn=cmd_commit)
    a = p.parse_args()
    a.fn(a)


if __name__ == '__main__':
    main()
