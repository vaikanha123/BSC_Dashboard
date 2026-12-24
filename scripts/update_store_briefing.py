"""update_store_briefing.py -- daily refresh of store-briefing.html's BRIEFING_DATA, including the
per-store "What to do today" call-outs. Run by daily_refresh.py after the footfall fetch.

Usage (from the repo root):
  python scripts/update_store_briefing.py --html store-briefing.html --sales <mtd csv>
      [--daywise-targets "Daywise October target.xlsx" --store-targets "OND overall target.xlsx"]
      [--compliance "Compliance Score Sheet - ....xlsx"]

Sources:
  - Sales: the month-to-date Shopify export (same file as the dashboards).
  - Targets: loaded ONCE per month with --daywise-targets (store + stylist revenue target per day)
    and --store-targets (monthly sheet: New Rev %, New/Repeat AOV, New/Rpt Cust, NC Conversion,
    New FF), then kept in data/briefing_targets.json so the daily run needs no xlsx.
  - Footfall: data/footfall_history_daily.csv (footfall.py fetch).
  - NPS and audit (compliance) score: the sales month's figures from the store audit report card's
    data (data/store_audit_nps.json, data/store_audit_data.js), so the two pages agree. A store
    with no survey responses yet this month shows no NPS. --compliance still overrides the audit
    score; with neither, it is carried forward from the page's previous BRIEFING_DATA.
  - Last month's ASP/UPT: index.html.
  - Refunds and credit notes by store: index.html (SEED_REFUNDS / SEED_CN, as on its Refunds & CN
    tab), rated against the store's own revenue over the days those files cover.

Target basis (same as the Store Pulse page, so the two can be cross-checked):
  month revenue target = the day-wise file's Store Total row; New/Repeat revenue targets = that
  total split by the monthly sheet's New Rev %; bill targets = New Cust / Rpt Cust; conversion
  target = NC Conversion, on new-customer footfall.

Call-outs: every store gets today's target and required run-rate, then up to three "focus" items
picked from four store-team levers (new-customer conversion, New AOV, repeat customers, Repeat
AOV) -- only the ones behind target, ranked by the revenue they have cost month to date -- and a
stylist line naming who is behind / ahead of their own day-wise target. Nothing is shown that the
store cannot act on today (see BSC_Dashboard_Runbook.md, briefing conventions).

Refunds and CNs: a store whose refunds are above REFUND_LIMIT of its revenue, or whose credit notes
are above the all-store credit-note rate, gets a call-out at the top of its briefing and is listed on
the store-select page, worst first.
"""
import argparse
import calendar
import csv
import datetime
import difflib
import json
import math
import os

import openpyxl

from bsc_common import REGION_MAP, load_sales_csv, replace_const, extract_const, syntax_check_html_js
from build_store_audit import NPS_STORES
from generate_briefing_data import build_stylist_breakdown, load_compliance, load_index_context

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TARGETS_PATH = os.path.join(ROOT, 'data', 'briefing_targets.json')
FOOTFALL_PATH = os.path.join(ROOT, 'data', 'footfall_history_daily.csv')
AUDIT_DATA_PATH = os.path.join(ROOT, 'data', 'store_audit_data.js')
AUDIT_NPS_PATH = os.path.join(ROOT, 'data', 'store_audit_nps.json')
MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
STORE_TARGET_ALIASES = {'MOI': 'Mall of India, Noida'}
MAX_FOCUS = 3
MIN_MISSED_BILLS = 3         # conversion is a call-out only once the gap is worth this many bills
MIN_BILLS_FOR_AOV = 5        # fewer bills than this and an AOV gap is noise, not a call-out
STYLIST_BEHIND = 0.8         # below 80% of own target-to-date = named as behind
UNTAGGED_SHARE = 0.08        # share of store revenue with no stylist on the bill worth calling out
# Refunds + credit notes, as a % of the store's own revenue over the same dates (user rule, 2026-10-23):
# a store is called out when its refunds are above REFUND_LIMIT, or its credit notes are above the
# all-store credit-note rate. Every store is held to this, whatever the amount.
REFUND_LIMIT = 0.006
REFUND_STORE_ALIAS = {'Viman Nagar': 'PMC Viman Nagar Pune', 'KEMPS CORNER': 'Kemps Corner'}  # as in index.html
REASON_NAMES = {'FITS': 'fit', 'FABS': 'fabric', 'CANC': 'cancelled orders', 'CUSTOMER CHANGED MIND': 'customer changed mind',
                'DELAYED DISPATCH': 'delayed dispatch', 'WRONG SIZE': 'wrong size', 'WRONG GARMENT': 'wrong garment',
                'FOOS': 'out of stock', 'DELAYED DELIVERY': 'delayed delivery', 'LOST': 'lost in transit', 'SDCD': 'SDCD'}
# What the store can do about its own main reason; added first to a flagged store's actions.
REASON_ACTIONS = {
    'fit': "Fit is the main reason here: recheck measurements and do a trial before handing over, and for ready-to-wear "
           "check the size against the customer's earlier orders.",
    'wrong size': "Wrong size is the main reason here: check the size on the bag against the bill before the customer leaves.",
    'fabric': "Fabric is the main reason here: at the time of order, show how the fabric behaves (creasing, shrinkage, "
              "sheerness), and tell HO if the complaints share a fabric or batch.",
    'cancelled orders': "Cancelled orders are the main reason here: before booking, confirm the delivery date, design and "
                        "measurements with the customer, and note why each one cancels.",
    'customer changed mind': "Customers changing their mind is the main reason here: confirm the choice and the exchange policy "
                             "at billing, and offer an exchange or alteration before any refund.",
    'out of stock': "Out of stock is the main reason here: check stock or fabric availability before confirming an order.",
}
ONE_OFF_SHARE = 0.5          # one order this share of a store's refunds + CNs = a single case, not a pattern
MAIN_REASON_SHARE = 0.3      # below this share no reason is "the main one" (no reason-specific action)


def reason_name(code):
    """Ledger / CX reason code -> plain name. Combined codes ('FITS / FOOS') count as the first."""
    first = str(code or '').replace(',', '/').split('/')[0].strip().upper()
    return REASON_NAMES.get(first, 'other')


def inr(n):
    n = int(round(abs(n)))
    s = str(n)
    head, tail = s[:-3], s[-3:]
    parts = []
    while len(head) > 2:
        parts.insert(0, head[-2:])
        head = head[:-2]
    if head:
        parts.insert(0, head)
    return 'Rs' + ','.join(parts + [tail])


def pct(x):
    return '%.0f%%' % (x * 100)


def load_daywise_targets(path):
    """(month 'YYYY-MM', {store: {'store': {date: target}, 'stylists': {name: {date: target}}}})."""
    wb = openpyxl.load_workbook(path, data_only=True)
    rows = list(wb[wb.sheetnames[0]].iter_rows(values_only=True))
    date_cols = [(i, c) for i, c in enumerate(rows[0]) if isinstance(c, (datetime.datetime, datetime.date))]
    if not date_cols:
        raise ValueError(f'No date columns in the header row of {path}')
    out = {}
    for r in rows[1:]:
        store, staff = r[1], r[2]
        if store is None or not staff:
            continue
        store = str(store).strip()
        series = {d.strftime('%Y-%m-%d'): round(float(r[i] or 0), 2) for i, d in date_cols}
        s = out.setdefault(store, {'store': None, 'stylists': {}})
        if str(staff).strip().lower() == 'store total':
            s['store'] = series
        else:
            s['stylists'][str(staff).strip()] = series
    unknown = [s for s in out if s not in REGION_MAP]
    if unknown:
        raise ValueError(f'Stores in {path} not in REGION_MAP: {unknown}')
    return date_cols[0][1].strftime('%Y-%m'), {s: v for s, v in out.items() if v['store']}


def load_store_targets(path, sheet):
    wb = openpyxl.load_workbook(path, data_only=True)
    rows = list(wb[sheet].iter_rows(values_only=True))
    hdr = [str(c).strip().lower() if c is not None else '' for c in rows[0]]
    keys = {'newRevShare': 'new rev %', 'newAov': 'new aov', 'repAov': 'repeat aov', 'newCust': 'new cust',
            'repCust': 'rpt cust', 'convTarget': 'nc conversion', 'newFF': 'new ff'}
    col = {k: hdr.index(v) for k, v in keys.items()}
    name_i = hdr.index('store name')
    out = {}
    for r in rows[1:]:
        if r[name_i] is None:
            continue
        name = STORE_TARGET_ALIASES.get(str(r[name_i]).strip(), str(r[name_i]).strip())
        if name not in REGION_MAP:
            print(f"[warn] '{name}' in {sheet} store targets is not a known store -- skipped")
            continue
        out[name] = {k: (float(r[i]) if isinstance(r[i], (int, float)) else None) for k, i in col.items()}
    return out


def load_footfall(month):
    """{store: {date: (new, repeat)}} for the month; a blank cell stays None (not recorded)."""
    out = {}
    with open(FOOTFALL_PATH, encoding='utf-8') as f:
        for r in csv.DictReader(f):
            if r['date'][:7] != month:
                continue
            num = lambda v: float(v) if v not in ('', None) else None
            out.setdefault(r['store'], {})[r['date']] = (num(r['new']), num(r['repeat']))
    return out


def match_stylist(name, by_norm, taken):
    """The sales-file stylist a target-file name refers to: exact (case-insensitive), else a unique
    close spelling or a shorter form of the same name ('Pari' / 'Pari Chauhan') at the same store."""
    n = name.lower().strip()
    if n in by_norm:
        return n
    free = [k for k in by_norm if k not in taken]
    close = [k for k in free if difflib.SequenceMatcher(None, n, k).ratio() >= 0.85
             or set(n.split()) < set(k.split()) or set(k.split()) < set(n.split())]
    return close[0] if len(close) == 1 else None


def seg_stats(sub):
    rev, bills, units = float(sub['Revenue'].sum()), int(sub['Order name'].nunique()), float(sub['Qty'].sum())
    return {'rev': rev, 'bills': bills, 'units': units, 'aov': rev / bills if bills else None,
            'asp': rev / units if units else None, 'upt': units / bills if bills else None}


def segment_block(a, rev_t, bills_t, aov_t):
    """Same field names the page already reads (see generate_briefing_data.segment_block)."""
    rev_rem, bills_rem = rev_t - a['rev'], bills_t - a['bills']
    b = {
        'targetRev': round(rev_t, 2), 'targetOrders': bills_t, 'achievedRev': round(a['rev'], 2),
        'achievedBills': a['bills'], 'achievedUnits': round(a['units'], 1),
        'currentAOV': round(a['aov'], 2) if a['aov'] else None,
        'currentASP': round(a['asp'], 2) if a['asp'] else None,
        'currentUPT': round(a['upt'], 3) if a['upt'] else None,
        'hoTargetAOV': aov_t, 'remainingRev': round(rev_rem, 2), 'remainingOrders': bills_rem,
        'noTarget': rev_t == 0 and a['rev'] == 0,
    }
    if rev_rem <= 0 and not b['noTarget']:
        b['status'], b['surplus'] = 'achieved', round(-rev_rem, 2)
    elif bills_rem > 0:
        b['status'], b['requiredAOV'] = 'on-track', round(rev_rem / bills_rem, 2)
    else:
        b['status'] = 'orders-hit-revenue-short'
    return b


def aov_action(label, a, target, prev_asp, prev_upt):
    """Call-out for a segment whose AOV is under target: says which of ASP / UPT is the drag and
    what closing it means per bill."""
    gap = target - a['aov']
    head = f"{label} AOV is {inr(a['aov'])} against a {inr(target)} target, {inr(gap)} short on every bill."
    upt_need = target / a['asp']
    extra = upt_need - a['upt']
    if extra >= 1:
        add = f"about {extra:.0f} more piece{'s' if round(extra) > 1 else ''} on every bill"
    else:
        add = f"one more piece on about 1 in every {max(2, round(1 / extra))} bills"
    upt_line = (f"Bills average {a['upt']:.2f} pieces; at current prices they need {upt_need:.2f} "
                f"({add}). Offer the add-on before billing: a second shirt, trousers or an accessory.")
    asp_line = (f"Pieces are selling at {inr(a['asp'])} each" +
                (f", down from {inr(prev_asp)} last month" if prev_asp and prev_asp > a['asp'] else '') +
                ". Show the higher-value fabrics and custom options first, entry-price pieces second.")
    if prev_asp and prev_upt:
        upt_is_drag = (a['upt'] - prev_upt) / prev_upt <= (a['asp'] - prev_asp) / prev_asp
        if upt_is_drag and prev_upt > a['upt']:
            upt_line = upt_line.replace('pieces;', f"pieces (was {prev_upt:.2f} last month);", 1)
        detail = upt_line if upt_is_drag else asp_line
    else:
        detail = upt_line
    return {'key': label.lower() + 'Aov', 'title': f'Lift {label} AOV', 'detail': head + ' ' + detail,
            'impact': round(gap * a['bills'])}


def build_store(store, sub, tg, ff, ctx, last_day, d_el, d_in, prev_audit):
    iso = last_day.isoformat()
    today = (last_day + datetime.timedelta(days=1)).isoformat()
    d_left = d_in - d_el
    day_t = tg['store']
    month_t = sum(day_t.values())
    todate_t = sum(v for d, v in day_t.items() if d <= iso)
    new, rep, allseg = seg_stats(sub[sub['Segment'] == 'new']), seg_stats(sub[sub['Segment'] == 'returning']), seg_stats(sub)
    share = tg.get('newRevShare')
    has_seg = share is not None
    new_rev_t = month_t * share if has_seg else 0.0
    new_bills_t = round(tg['newCust']) if has_seg and tg.get('newCust') else 0
    rep_bills_t = round(tg['repCust']) if has_seg and tg.get('repCust') else 0
    new_block = segment_block(new, new_rev_t, new_bills_t, tg.get('newAov'))
    rep_block = segment_block(rep, month_t - new_rev_t if has_seg else 0.0, rep_bills_t, tg.get('repAov'))

    prev_upt, prev_aov = ctx['prevMonthStoreUPT'].get(store), ctx['prevMonthStoreAOV'].get(store)
    prev = None
    if prev_upt and prev_aov:
        prev = {'upt': prev_upt.get('upt'), 'newUpt': prev_upt.get('newUpt'), 'repUpt': prev_upt.get('repUpt'),
                'newAsp': round(prev_aov['newAov'] / prev_upt['newUpt'], 2) if prev_upt.get('newUpt') else None,
                'repAsp': round(prev_aov['repAov'] / prev_upt['repUpt'], 2) if prev_upt.get('repUpt') else None,
                'newAov': prev_aov.get('newAov'), 'repAov': prev_aov.get('repAov')}

    # ---- new-customer conversion, only over days whose footfall was actually recorded
    new_by_day = sub[sub['Segment'] == 'new'].groupby('Day_str')['Order name'].nunique().to_dict()
    ff_days = {d: v for d, v in ff.items() if d <= iso and v[0] is not None and (v[0] or 0) + (v[1] or 0) > 0}
    ff_new = sum(v[0] for v in ff_days.values())
    conv_bills = sum(new_by_day.get(d, 0) for d in ff_days)
    conv = conv_bills / ff_new if ff_new else None
    conv_t = tg.get('convTarget')
    if conv is not None:
        new_block.update({'ffAchieved': round(ff_new, 1), 'ffDays': len(ff_days)})
        if conv > 1.0:
            new_block['ffUnreliable'] = True
            conv = None
        else:
            new_block['currentConversion'] = round(conv, 4)
    if conv_t:
        new_block['targetConversion'] = round(conv_t, 4)

    # ---- pace line (always shown) + ranked focus items
    ach = allseg['rev']
    gap = todate_t - ach
    need_day = max(month_t - ach, 0) / d_left if d_left else None
    today_t = day_t.get(today)
    pace = {'aheadBy': round(-gap), 'todayTarget': today_t, 'needPerDay': round(need_day) if need_day is not None else None,
            'runRate': round(ach / d_el)}
    y_rev = float(sub[sub['Day_str'] == iso]['Revenue'].sum())
    yesterday = {'date': iso, 'rev': round(y_rev, 2), 'target': day_t.get(iso),
                 'bills': int(sub[sub['Day_str'] == iso]['Order name'].nunique())}

    focus = []
    missed = (conv_t - conv) * ff_new if conv is not None and conv_t else 0
    exp_walkins = None   # new walk-ins expected today: average of recorded days of the same kind (weekday / weekend)
    if ff_days:
        wknd = datetime.date.fromisoformat(today).weekday() >= 5
        same_kind = [v[0] for d, v in ff_days.items() if (datetime.date.fromisoformat(d).weekday() >= 5) == wknd]
        exp_walkins = round(sum(same_kind) / len(same_kind) if same_kind else ff_new / len(ff_days), 1)
    if missed >= MIN_MISSED_BILLS:
        weekend = datetime.date.fromisoformat(today).weekday() >= 5
        same = [v[0] for d, v in ff_days.items() if (datetime.date.fromisoformat(d).weekday() >= 5) == weekend]
        exp = sum(same) / len(same) if same else ff_new / len(ff_days)
        detail = (f"{pct(conv)} of new walk-ins have bought ({conv_bills} of {ff_new:.0f}) against a {pct(conv_t)} target, "
                  f"about {missed:.0f} bills missed so far.")
        if exp >= 1:
            goal, now = math.ceil(exp * conv_t), round(exp * conv)
            detail += (f" Expect around {exp:.0f} new walk-ins today: bill at least {goal} of them"
                       + (f" (your current rate would give {now})" if now < goal else '')
                       + ". Greet and start a fitting with every new walk-in.")
        focus.append({'key': 'conversion', 'title': 'Convert more new walk-ins', 'detail': detail,
                      'impact': round(missed * (new['aov'] or 0))})
    if new['bills'] >= MIN_BILLS_FOR_AOV and tg.get('newAov') and new['aov'] < tg['newAov']:
        focus.append(aov_action('New', new, tg['newAov'], prev and prev['newAsp'], prev and prev['newUpt']))
    if rep_bills_t and rep['bills'] / d_el * d_in < rep_bills_t:
        need = rep_bills_t - rep['bills']
        detail = (f"{rep['bills']} repeat customers so far against a month target of {rep_bills_t}; on this pace the month ends at "
                  f"{rep['bills'] / d_el * d_in:.0f}.")
        if d_left:
            detail += (f" You need {need} more in {d_left} days, about {math.ceil(need / d_left)} a day (so far {rep['bills'] / d_el:.1f} a day)."
                       " Call past customers before the store gets busy: start with those due a reorder and anyone with an order ready for pickup.")
        focus.append({'key': 'repeat', 'title': 'Bring back repeat customers', 'detail': detail,
                      'impact': round((rep_bills_t * d_el / d_in - rep['bills']) * (rep['aov'] or tg.get('repAov') or 0))})
    if rep['bills'] >= MIN_BILLS_FOR_AOV and tg.get('repAov') and rep['aov'] < tg['repAov']:
        focus.append(aov_action('Repeat', rep, tg['repAov'], prev and prev['repAsp'], prev and prev['repUpt']))
    focus.sort(key=lambda f: -f['impact'])

    # ---- stylists against their own day-wise targets
    stylists = build_stylist_breakdown(sub)
    by_norm = {s['name'].lower(): s for s in stylists}
    taken, no_sales = set(), []
    names = sorted(tg.get('stylists', {}), key=lambda n: n.lower() not in by_norm)   # exact matches claim first
    for name in names:
        series = tg['stylists'][name]
        mtd_t = sum(v for d, v in series.items() if d <= iso)
        key = match_stylist(name, by_norm, taken)
        if key is None:
            # A target but no bills under that name: on leave, moved store, or not being tagged --
            # not something to print as "0% of target".
            if mtd_t > 0:
                no_sales.append(name)
            continue
        taken.add(key)
        by_norm[key].update({'targetToDate': round(mtd_t, 2), 'monthTarget': round(sum(series.values()), 2),
                             'todayTarget': series.get(today)})
    rated = [s for s in stylists if s.get('targetToDate')]
    behind = sorted((s for s in rated if s['totalRev'] / s['targetToDate'] < STYLIST_BEHIND), key=lambda s: s['totalRev'] / s['targetToDate'])
    ahead = sorted((s for s in rated if s['totalRev'] >= s['targetToDate']), key=lambda s: -s['totalRev'] / s['targetToDate'])
    stylist_notes = []
    if behind:
        stylist_notes.append({'kind': 'behind', 'text': 'Behind their own target to date: ' + '; '.join(
            f"{s['name']} at {pct(s['totalRev'] / s['targetToDate'])} ({inr(s['targetToDate'] - s['totalRev'])} short"
            + (f", today's target {inr(s['todayTarget'])}" if s.get('todayTarget') else '') + ')' for s in behind[:3])
            + '. Agree a number for today with each of them at the morning huddle.'})
    if ahead:
        stylist_notes.append({'kind': 'ahead', 'text': 'Ahead of target: ' + ', '.join(
            f"{s['name']} ({pct(s['totalRev'] / s['targetToDate'])})" for s in ahead[:2]) + '. Call it out in the huddle.'})
    if no_sales:
        stylist_notes.append({'kind': 'untagged', 'text': 'Has a target but no bills in their name this month: ' + ', '.join(no_sales)
                              + '. If they are on the floor, check they are being tagged on their bills.'})
    products = sub[sub['Line type'] != 'shipping'] if 'Line type' in sub.columns else sub
    untagged = float(products[products['Stylist'] == '']['Revenue'].sum())
    if ach and untagged / ach >= UNTAGGED_SHARE:
        stylist_notes.append({'kind': 'untagged', 'text': f"{inr(untagged)} of sales ({pct(untagged / ach)}) has no stylist on the bill. "
                              "Tag the assisting stylist on every bill so it counts towards their target."})

    return {
        'region': REGION_MAP[store], 'monthTarget': round(month_t, 2), 'monthTargetToDate': round(todate_t, 2),
        'achievedTotal': round(ach, 2), 'new': new_block, 'rep': rep_block, 'prevMonth': prev,
        'nps': ctx['npsByStore'].get(store), 'audit': prev_audit, 'stylists': stylists,
        'today': {'pace': pace, 'yesterday': yesterday, 'focus': focus[:MAX_FOCUS], 'stylistNotes': stylist_notes,
                  'expNewWalkins': exp_walkins},
        'allUpt': round(allseg['units'] / allseg['bills'], 3) if allseg['bills'] else None,
    }


def load_returns(index_path, month):
    """This month's refunds and credit notes by store from index.html (SEED_REFUNDS / SEED_CN), or
    None when the month has neither. 'through' holds each file's own last processed date: the two can
    arrive weeks apart, so each is rated against revenue over its own days."""
    with open(index_path, encoding='utf-8') as f:
        content = f.read()
    key = MONTHS[int(month[5:]) - 1] + '-' + month[:4]
    out = {'reasons': {}, 'through': {}}
    for kind, const in (('refund', 'SEED_REFUNDS'), ('cn', 'SEED_CN')):
        try:
            m = extract_const(content, const)['byMonth'].get(key)
        except Exception:
            m = None
        if not m:
            return None
        amt, cnt, why, top = {}, {}, {}, {}
        for st, v in m.get('byStore', {}).items():
            n = m.get('byStoreCount', {}).get(st, 0)
            reasons = m.get('byStoreReason', {}).get(st, {})
            orders = m.get('byStoreTop', {}).get(st, [])
            st = REFUND_STORE_ALIAS.get(st, st)
            amt[st] = amt.get(st, 0) + v
            cnt[st] = cnt.get(st, 0) + n
            for code, a in reasons.items():
                why.setdefault(st, {})
                why[st][reason_name(code)] = why[st].get(reason_name(code), 0) + a
            top.setdefault(st, []).extend((o, a, reason_name(code)) for o, a, code in orders)
        # byStoreReason / byStoreTop are absent for files loaded before 2026-10-21: reasons are then
        # left out of the call-out rather than guessed.
        out[kind] = {'amt': amt, 'cnt': cnt, 'why': why, 'top': top}
        reasons = m.get('byReasonOffline') or {}
        tot = sum(reasons.values())
        top = max(reasons, key=reasons.get) if reasons else None
        out['reasons'][kind] = (REASON_NAMES.get(top), reasons[top] / tot) if top and tot else (None, 0)
        out['through'][kind] = m.get('through')
    return out


def store_reasons(why, why_rate, net_why, returns, store, r, net_cn):
    """(sentence on why the store's refunds + CNs are high, its main reason, order no. if one order is
    ONE_OFF_SHARE or more of the total). ('', None, None) when the files carry no per-store reasons."""
    both = r['refund'] + r['cn']
    if not why or not both:
        return '', None, None
    ranked = sorted(why.items(), key=lambda kv: -kv[1])
    main, main_amt = ranked[0]
    parts = [f"{main} {inr(main_amt)} ({pct(main_amt / both)} of it; {why_rate[main] * 100:.1f}% of revenue against "
             f"{net_why.get(main, 0) * 100:.1f}% across stores)"]
    parts += [f"{w} {inr(a)} ({pct(a / both)})" for w, a in ranked[1:3] if a / both >= 0.1]
    line = ('Why: ' if main_amt / both >= MAIN_REASON_SHARE else 'Why: no single reason stands out; ') + ', then '.join(parts) + '.'
    if main_amt / both < MAIN_REASON_SHARE:
        main = None
    # The same order can have both a refund and a credit note: add them up before ranking.
    orders = {}
    for k in ('refund', 'cn'):
        for o, a, w in returns[k]['top'].get(store, []):
            amt, ws, by = orders.get(o, (0, {}, {'refund': 0, 'cn': 0}))
            ws[w] = ws.get(w, 0) + a
            by[k] += a
            orders[o] = (amt + a, ws, by)
    one_off = None
    if orders:
        o, (a, ws, by) = max(orders.items(), key=lambda kv: kv[1][0])
        w = max(ws, key=ws.get).replace('cancelled orders', 'cancelled order')
        if a / both >= ONE_OFF_SHARE:
            one_off = o
            rest = {k: (r[k] - by[k]) / r['rev'][k] for k in ('refund', 'cn')}
            below = rest['refund'] <= REFUND_LIMIT and rest['cn'] <= net_cn
            line += (f" One order, {o} ({w}, {inr(a)}), is {pct(a / both)} of the total; without it refunds are "
                     f"{rest['refund'] * 100:.1f}% and credit notes {rest['cn'] * 100:.1f}% of revenue"
                     + (", below the call-out lines." if below else '.'))
        elif a / both >= 0.2:
            line += f" Largest single case: {o} ({w}, {inr(a)}), {pct(a / both)} of the total."
    return line, main, one_off


def returns_watch(stores, subs, returns, last_day):
    """Adds 'returns' to each store's briefing and returns ({'refund': through, 'cn': through}, all-store
    rate, stores to call out worst first). Refunds are a % of the store's own revenue over the days the
    refund file covers, credit notes over the days the CN file covers, each against the same rate across
    all briefing stores; the combined rate is the sum of the two."""
    kinds = ('refund', 'cn')
    through = {k: min(returns['through'][k] or last_day.isoformat(), last_day.isoformat()) for k in kinds}
    rows = {}
    for store, sub in subs.items():
        rows[store] = {'rev': {k: float(sub[sub['Day_str'] <= through[k]]['Revenue'].sum()) for k in kinds},
                       'refund': returns['refund']['amt'].get(store, 0), 'cn': returns['cn']['amt'].get(store, 0),
                       'refundCount': returns['refund']['cnt'].get(store, 0), 'cnCount': returns['cn']['cnt'].get(store, 0)}
    tot_rev = {k: sum(r['rev'][k] for r in rows.values()) for k in kinds}
    if not all(tot_rev.values()):
        return through, None, []
    net = {k: sum(r[k] for r in rows.values()) / tot_rev[k] for k in kinds}
    net_all = net['refund'] + net['cn']
    # Reasons per store, refunds and CNs together, and the all-store rate of each reason
    store_why, store_why_rate, net_why = {s: {} for s in rows}, {s: {} for s in rows}, {}
    for s in rows:
        for k in kinds:
            for why, a in returns[k]['why'].get(s, {}).items():
                store_why[s][why] = store_why[s].get(why, 0) + a
                if rows[s]['rev'][k]:
                    store_why_rate[s][why] = store_why_rate[s].get(why, 0) + a / rows[s]['rev'][k]
                net_why[why] = net_why.get(why, 0) + a / tot_rev[k]
    span = {k: f"1–{int(through[k][8:])} {MONTHS[int(through[k][5:7]) - 1]}" for k in kinds}
    period = span['cn'] if span['cn'] == span['refund'] else f"{span['refund']} (refunds) and {span['cn']} (credit notes)"
    label = {'refund': 'refunds', 'cn': 'credit notes'}
    flagged = []
    for store, r in rows.items():
        if not all(r['rev'].values()):
            continue
        rate = {k: r[k] / r['rev'][k] for k in kinds}
        both = r['refund'] + r['cn']
        over = {'refund': rate['refund'] > REFUND_LIMIT, 'cn': rate['cn'] > net['cn']}
        high = over['refund'] or over['cn']
        block = {'through': through['refund'], 'cnThrough': through['cn'], 'refund': round(r['refund']), 'cn': round(r['cn']),
                 'refundCount': r['refundCount'], 'cnCount': r['cnCount'], 'refundRate': round(rate['refund'], 4),
                 'cnRate': round(rate['cn'], 4), 'rate': round(rate['refund'] + rate['cn'], 4), 'netRefundRate': round(net['refund'], 4),
                 'netCnRate': round(net['cn'], 4), 'netRate': round(net_all, 4), 'high': high}
        if high:
            parts = [k for k in ('refund', 'cn') if over[k]]
            limit = {'refund': f"the {REFUND_LIMIT * 100:.1f}% limit", 'cn': f"the all-store average of {net['cn'] * 100:.1f}%"}
            figs = '; '.join(f"{label[k]} {inr(r[k])} over {r[k + 'Count']} item{'s' if r[k + 'Count'] != 1 else ''}, {rate[k] * 100:.1f}% of revenue "
                             f"({'above' if over[k] else 'not above'} {limit[k]})" for k in ('refund', 'cn') if r[k])
            detail = (f"{inr(both)} went back as refunds and credit notes in {period}, {(rate['refund'] + rate['cn']) * 100:.1f}% of the store's revenue. "
                      f"{figs[0].upper() + figs[1:]}.")
            actions = []
            why_line, main_why, one_off = store_reasons(store_why[store], store_why_rate[store], net_why, returns, store, r, net['cn'])
            if one_off:
                actions.append(f"Check order {one_off} with HO first: it is most of this, so the store may not have a "
                               "wider problem.")
            elif main_why in REASON_ACTIONS:
                actions.append(REASON_ACTIONS[main_why])
            if 'refund' in parts:
                why, share = returns['reasons']['refund']
                actions.append("No refund without the SM's sign-off. For a complaint, offer an alteration, a remake or an "
                               "exchange first" + (f" (across stores, {why} is behind {pct(share)} of store refunds this month)"
                                                    if why else '') + '.')
            if 'cn' in parts:
                why, share = returns['reasons']['cn']
                actions.append("Before raising a credit note, try to solve it on the spot with an alteration or exchange. "
                               "At the time of order, recheck measurements, fabric and the delivery date with the customer"
                               + (f" (across stores, the biggest reason for credit notes is {why}, {pct(share)})" if why else '')
                               + '.')
            block.update({'title': 'High ' + ' and '.join(label[k] for k in parts), 'detail': detail, 'actions': actions,
                          'why': why_line, 'mainReason': 'one large case' if one_off else (main_why or 'mixed')})
            flagged.append(store)
        stores[store]['returns'] = block
    flagged.sort(key=lambda s: -stores[s]['returns']['rate'])
    return through, net_all, flagged


def load_audit_scores(month):
    """This month's NPS and compliance score per store, worked out the way store-audit.html does.

    Returns (nps, audit), both keyed by the briefing's store names:
      nps[store]   = {'score': promoters minus detractors over responses x 100, 'n': responses}
      audit[store] = {'current': mean of the parameters' score/max over the month's weeks, 'currentLabel': 'Oct W1'}
    plus nps['_label'] = the survey's date range for the month (e.g. '1–11 Oct').
    """
    name = lambda audit_store: next((k for k, v in NPS_STORES.items() if v == audit_store), audit_store)
    nps, audit = {}, {}
    if os.path.exists(AUDIT_NPS_PATH):
        with open(AUDIT_NPS_PATH, encoding='utf-8') as f:
            raw = json.load(f)
        m = next((x for x in raw.get('months', []) if x['key'] == month), None)
        if m:
            nps['_label'] = m['range']
            for st, by_month in raw.get('stores', {}).items():
                c = by_month.get(month)
                if c and sum(c):
                    nps[name(st)] = {'score': round((c[0] - c[2]) / sum(c) * 100, 1), 'n': sum(c)}
    if os.path.exists(AUDIT_DATA_PATH):
        with open(AUDIT_DATA_PATH, encoding='utf-8') as f:
            js = f.read()
        raw = json.loads(js[js.index('{'):js.rindex('}') + 1])
        weeks = sorted(next((x['weeks'] for x in raw['months'] if x['key'] == month), {}))
        label = MONTHS[int(month[5:]) - 1] + ' ' + (weeks[0] if len(weeks) == 1 else f'{weeks[0]}–{weeks[-1]}') if weeks else None
        for st, by_week in raw.get('comp', {}).get(month, {}).items():
            pcts = []
            for pi in range(len(raw['compParams'])):
                cells = [w[pi] for w in by_week.values() if pi < len(w) and w[pi]]
                mx = sum(c[1] for c in cells)
                if mx > 0:
                    pcts.append(sum(c[0] for c in cells) / mx * 100)
            if pcts:
                audit[name(st)] = {'current': round(sum(pcts) / len(pcts), 1), 'currentLabel': label}
    return nps, audit


# ---- Page 1 "Today" plan + store/stylist grid (user request 2026-11-27, layout = option C "Grid" of
# drafts/briefing-options.html): bills still needed to the month target (repeat bills are how LTR moves),
# calls to make, and each stylist's own list for the day.
AUDIT_FIT_PATH = os.path.join(ROOT, 'data', 'store_audit_fit.json')
ORDERS_DIR = os.path.join(ROOT, 'data', 'shopify_orders')   # git-ignored (PII); only on the machine that runs the refresh
CALLS_PER_REPEAT_BILL = 11   # about 1 in 11 customers called by stores in Oct 2026 bought that month (8.8%, Oct store calling report)
MAX_DAY_STRETCH = 2         # a day's bill ask is capped at twice the store's / stylist's own daily average so far:
                            # near month end the whole gap over 1-2 days is not a plan anyone can act on
SCORE_GOOD, SCORE_WARN = 70, 50   # NPS, fit and compliance colours, as on store-audit.html
# A missed compliance parameter -> what the store does about it today. "Pre Confirmed" checks that
# pre-confirmed orders are moved to "ordered" on time, not that every order is pre-confirmed (user, 2026-11-19).
COMPLIANCE_ACTIONS = {
    'Footfall': 'Record new and repeat footfall every day',
    'NPS Calling': 'Make the NPS calls to every passive and detractor customer',
    'At Store Calling': 'Make the at-store calls for orders ready for pickup',
    'Delay Calling': 'Call every customer whose order is delayed',
    'Pre Confirmed': 'Move pre-confirmed orders to "ordered" on time',
    'Alteration': 'Close alterations on time',
    'Staff Grooming': 'Check staff grooming before the store opens',
    'Calling': 'Log every customer call in the calling sheet',
}


def load_stylist_scores(month):
    """{audit store name: {'nps': {stylist: [promoters, passives, detractors]}, 'fit': {stylist: [very satisfied, n]}}}
    from the per-reply NPS file and the fit campaign's order IDs (stylist from order_details.csv.gz).
    Empty when the git-ignored orders folder is not on this machine."""
    out = {}
    raw_path = os.path.join(ORDERS_DIR, 'nps_raw.json')
    if os.path.exists(raw_path):
        with open(raw_path, encoding='utf-8') as f:
            raw = json.load(f)
        if raw.get('month') == month:
            h = raw['header']
            i_store, i_grp, i_cnt, i_sty = h.index('Store'), h.index('NPS group'), h.index('Counted in NPS'), h.index('Stylist')
            for r in raw['rows']:
                if r[i_cnt] != 'Yes' or not r[i_sty]:
                    continue
                c = out.setdefault(NPS_STORES.get(r[i_store], r[i_store]), {}).setdefault('nps', {}).setdefault(r[i_sty], [0, 0, 0])
                c[{'Promoter': 0, 'Passive': 1, 'Detractor': 2}.get(r[i_grp], 1)] += 1
    od_path = os.path.join(ORDERS_DIR, 'order_details.csv.gz')
    if os.path.exists(AUDIT_FIT_PATH) and os.path.exists(od_path):
        with open(AUDIT_FIT_PATH, encoding='utf-8') as f:
            fit = json.load(f)
        want = {}
        for st, by_month in fit.get('detail', {}).items():
            for row in by_month.get(month, []):
                want[row[2]] = (st, row[0])
        import gzip
        with gzip.open(od_path, 'rt', encoding='utf-8') as f:
            for row in csv.DictReader(f):
                hit = want.get(row['order'])
                if hit and row.get('stylist'):
                    c = out.setdefault(hit[0], {}).setdefault('fit', {}).setdefault(row['stylist'], [0, 0])
                    c[0] += hit[1] == 0
                    c[1] += 1
    return out


def load_store_fit_and_misses(month):
    """({audit store: [very satisfied, neutral, not satisfied]}, {audit store: [(param, score, max, week)]}):
    this month's fit counts, and each compliance parameter scored below its max in its latest week."""
    fit, misses = {}, {}
    if os.path.exists(AUDIT_FIT_PATH):
        with open(AUDIT_FIT_PATH, encoding='utf-8') as f:
            for st, by_month in json.load(f).get('stores', {}).items():
                if by_month.get(month):
                    fit[st] = by_month[month]
    if os.path.exists(AUDIT_DATA_PATH):
        with open(AUDIT_DATA_PATH, encoding='utf-8') as f:
            js = f.read()
        raw = json.loads(js[js.index('{'):js.rindex('}') + 1])
        for st, by_week in raw.get('comp', {}).get(month, {}).items():
            for pi, param in enumerate(raw['compParams']):
                latest = [(w, v[pi]) for w, v in sorted(by_week.items()) if pi < len(v) and v[pi] and v[pi][1]]
                if latest:
                    w, (sc, mx) = latest[-1]
                    if sc < mx:
                        misses.setdefault(st, []).append((param, sc, mx, w))
    return fit, misses


LTR_PATH = os.path.join(ROOT, 'data', 'ltr_base.json')


def load_ltr_base(month, df):
    """{store: lifetime customer base at the start of `month`} (Store Pulse method, as in elevate_tracker.py).
    Records this month's distinct new customers per store in data/ltr_base.json on every run, so the
    last run of a month leaves its full count there and the next month's base rolls forward from it."""
    if not os.path.exists(LTR_PATH):
        return {}
    with open(LTR_PATH, encoding='utf-8') as f:
        led = json.load(f)
    new = df[df['Segment'] == 'new'].groupby('POS location name')['Customer ID'].nunique()
    led.setdefault('new', {})[month] = {s: int(n) for s, n in sorted(new.items())}
    with open(LTR_PATH, 'w', encoding='utf-8') as f:
        json.dump(led, f, indent=1)
    starts = sorted(m for m in led['base_start'] if m <= month)
    if not starts:
        return {}
    m = starts[-1]
    base = dict(led['base_start'][m])
    while m < month:
        if m not in led['new']:
            print(f'  [note] no new-customer count for {m} in data/ltr_base.json: LTR left blank')
            return {}
        for s in base:
            base[s] += led['new'][m].get(s, 0)
        y, mo = int(m[:4]), int(m[5:])
        m = '%04d-%02d' % (y + mo // 12, mo % 12 + 1)
    return base


def per_day(to_go, done, d_left, d_el):
    """Bills to ask for today: the gap spread over the days left, at most MAX_DAY_STRETCH x the daily average so far."""
    if to_go <= 0:
        return 0
    return min(math.ceil(to_go / d_left), max(1, math.ceil(MAX_DAY_STRETCH * done / d_el)))


def status(done, want):
    if not want:
        return 'na'
    r = done / want
    return 'good' if r >= 1 else 'warn' if r >= 0.9 else 'bad'


def score_status(v):
    return 'na' if v is None else 'good' if v >= SCORE_GOOD else 'warn' if v >= SCORE_WARN else 'bad'


def build_plan(store, d, d_el, d_in, audit_name, sty_scores, store_fit, misses, month_label):
    """d['plan']: the store row, the stylist rows and today's numbered actions for page 1."""
    d_left = max(d_in - d_el, 1)
    frac = d_el / d_in
    new, rep, t = d['new'], d['rep'], d['today']
    prev = d.get('prevMonth') or {}
    new_t, rep_t = new.get('targetOrders') or 0, rep.get('targetOrders') or 0
    new_go, rep_go = max(new_t - new['achievedBills'], 0), max(rep_t - rep['achievedBills'], 0)
    rep_day, new_day = per_day(rep_go, rep['achievedBills'], d_left, d_el), per_day(new_go, new['achievedBills'], d_left, d_el)
    calls = rep_day * CALLS_PER_REPEAT_BILL
    upt, prev_upt = d.get('allUpt'), prev.get('upt')
    nps_c = None
    fit_c = store_fit.get(audit_name)
    fit = round(fit_c[0] / sum(fit_c) * 100) if fit_c and sum(fit_c) else None
    sc = sty_scores.get(audit_name, {})

    # ---- stylists with a target this month
    rows = []
    for s in d.get('stylists', []):
        if not s.get('monthTarget'):
            continue
        share = s['monthTarget'] / d['monthTarget'] if d['monthTarget'] else 0
        nb_t, rb_t = round(new_t * share), round(rep_t * share)
        nb, rb = s['new']['bills'], s['rep']['bills']
        nb_go, rb_go = max(nb_t - nb, 0), max(rb_t - rb, 0)
        units = (s['new']['units'] or 0) + (s['rep']['units'] or 0)
        s_upt = units / s['totalBills'] if s['totalBills'] else None
        n = sc.get('nps', {}).get(s['name'])
        f = sc.get('fit', {}).get(s['name'])
        s_nps = round((n[0] - n[2]) / sum(n) * 100) if n and sum(n) else None
        s_fit = round(f[0] / f[1] * 100) if f and f[1] else None
        items = []
        nb_day, rb_day = per_day(nb_go, nb, d_left, d_el), per_day(rb_go, rb, d_left, d_el)
        if nb_day or rb_day:
            items.append(' + '.join(x for x in ((f'{nb_day} new' if nb_day else ''), (f'{rb_day} repeat' if rb_day else '')) if x) + (' bills' if max(nb_day, rb_day) > 1 else ' bill'))
        if rb_day:
            items.append(f'{rb_day * CALLS_PER_REPEAT_BILL} calls')
        if s_upt is not None and upt and s_upt < upt:
            items.append('Add 1 piece to every bill')
        cb = (n[1] + n[2]) if n else 0
        if cb:
            items.append(f"Call back {cb} NPS customer{'s' if cb > 1 else ''}")
        rev_go = s['monthTarget'] - s['totalRev']
        rows.append({
            'name': s['name'], 'pct': round(s['totalRev'] / s['targetToDate'] * 100) if s.get('targetToDate') else None,
            'newBills': [nb, nb_t, status(nb, nb_t * frac)], 'repBills': [rb, rb_t, status(rb, rb_t * frac)],
            'upt': [round(s_upt, 2) if s_upt else None, 'good' if s_upt and upt and s_upt >= upt else 'warn' if s_upt else 'na'],
            'nps': [s_nps, score_status(s_nps), sum(n) if n else 0], 'fit': [s_fit, score_status(s_fit), f[1] if f else 0],
            'today': {'amt': s.get('todayTarget'), 'ok': 'Bill targets met' if not (nb_go or rb_go) else None, 'items': items,
                      'note': (f'{inr(rev_go)} to the month target' if rev_go > 0 else 'Month revenue target hit')},
        })

    # ---- today's actions for the whole store, the revenue levers first. Each is [title, why, metric];
    # the page shows it beside that metric's bar (target, repBills, conv, upt, nps, comp).
    acts = []
    if rep_go:
        capped = rep_day < math.ceil(rep_go / d_left)
        why = ((f"{rep_go} repeat bills to the month target; aim for {rep_day} today (twice your daily average so far). " if capped else
                f"{rep_day} repeat bill{'s' if rep_day > 1 else ''} {'are' if rep_day > 1 else 'is'} needed {'today' if d_left == 1 else 'a day'}. ")
               + f"About 1 in {CALLS_PER_REPEAT_BILL} called customers buys. Call customers with an order ready for pickup or a reorder due first.")
        call_miss = next((m for m in misses.get(audit_name, []) if m[0] == 'Calling'), None)
        if call_miss:
            why += f" Log every call (calling compliance: {call_miss[1]:.0f} of {call_miss[2]:.0f} in {month_label} {call_miss[3]})."
        acts.append([f'{calls} calls to past customers', why, 'repBills'])
    conv, conv_t, exp = new.get('currentConversion'), new.get('targetConversion'), t.get('expNewWalkins')
    if conv is not None and conv_t and conv < conv_t and exp and exp >= 1:
        nb_goal = math.ceil(exp * conv_t)
        acts.append([f"{nb_goal} new bill{'s' if nb_goal != 1 else ''}",
                     f'New-customer conversion is {pct(conv)} against a {pct(conv_t)} target. Start a fitting with every new walk-in.', 'conv'])
    # LTR = repeat customers this month, projected to the full month, / lifetime customer base at the
    # start of the month (Store Pulse). Target = the month's repeat-customer target (Rpt Cust) / the same base.
    ltr = ltr_t = None
    lb = d.get('ltrBase')
    if lb:
        ltr = d['repCustomers'] * d_in / d_el / lb
        ltr_t = rep_t / lb if rep_t else None
        if ltr_t and ltr < ltr_t:
            more = max(rep_t - d['repCustomers'], 0)
            acts.append([f'Bring back {more} more past customer{"s" if more != 1 else ""} this month',
                         f"LTR is {ltr * 100:.2f}% against a {ltr_t * 100:.2f}% target: {d['repCustomers']} repeat customers so far, "
                         f"about {round(ltr * lb)} by month end at this pace, out of {lb:,} lifetime customers. "
                         f"The target is {rep_t} repeat customers.", 'ltr'])
    n_upt, p_upt = new.get('currentUPT'), prev.get('newUpt')
    if n_upt and p_upt and n_upt < p_upt:
        every = max(1, round(1 / (p_upt - n_upt)))
        acts.append([f"Add 1 piece on {'every new bill' if every == 1 else f'every {every}th new bill' if every > 3 else 'every 2nd new bill' if every == 2 else 'every 3rd new bill'}",
                     f'New-bill UPT is {n_upt:.2f} (it was {p_upt:.2f} last month). Offer a second shirt, trousers or an accessory before billing.', 'upt'])
    by_sty = sc.get('nps', {})
    det = sum(v[2] for v in by_sty.values()); pas = sum(v[1] for v in by_sty.values())
    if det or pas:
        who = [k for k, v in by_sty.items() if v[1] + v[2]]
        parts = ([f"{det} detractor"] if det else []) + ([f"{pas} passive"] if pas else [])
        acts.append([f'Call back {det + pas} NPS customer{"s" if det + pas > 1 else ""}',
                     ' and '.join(parts) + ' NPS customer' + ('s' if det + pas > 1 else '') + ' this month'
                     + (f", from {', '.join(who[:-1]) + ' and ' + who[-1] if len(who) > 1 else who[0]}'s bills." if who else '.'), 'nps'])
    for param, s_, mx, w in misses.get(audit_name, []):
        if param == 'Calling' and rep_go:
            continue   # already in the calls action
        acts.append([COMPLIANCE_ACTIONS.get(param, f'Fix {param}'), f'{s_:.0f} of {mx:.0f} in {month_label} {w}.', 'comp'])
    for note in t.get('stylistNotes', []):
        if note['kind'] == 'untagged':
            acts.append(['Tag the stylist on every bill', note['text'], 'target'])

    nps = d.get('nps')
    comp = d['audit']['current'] if d.get('audit') else None
    d['plan'] = {
        'todayTarget': t['pace'].get('todayTarget'),
        'bills': {'rep': [rep['achievedBills'], rep_t, rep_go, rep_day], 'new': [new['achievedBills'], new_t, new_go, new_day]},
        'store': {
            'pct': round(d['achievedTotal'] / d['monthTargetToDate'] * 100) if d['monthTargetToDate'] else None,
            'newBills': status(new['achievedBills'], new_t * frac), 'repBills': status(rep['achievedBills'], rep_t * frac),
            'upt': [round(upt, 2) if upt else None, prev_upt, 'good' if upt and prev_upt and upt >= prev_upt else 'warn' if upt else 'na'],
            'conv': [conv, conv_t, ('good' if conv >= conv_t else 'bad') if conv is not None and conv_t else 'na'],
            'ltr': [round(ltr, 5) if ltr is not None else None, round(ltr_t, 5) if ltr_t else None,
                    status(ltr, ltr_t) if ltr is not None and ltr_t else 'na', lb],
            'nps': [nps, score_status(nps), (d.get('npsMeta') or {}).get('n')],
            'comp': [comp, score_status(comp), (d.get('audit') or {}).get('currentLabel')],
            'fit': [fit, score_status(fit), sum(fit_c) if fit_c else 0],
            'today': {'calls': calls, 'newDay': new_day, 'repDay': rep_day},
        },
        'stylists': rows, 'actions': acts, 'callsPerRepeatBill': CALLS_PER_REPEAT_BILL,
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--html', required=True)
    ap.add_argument('--sales', required=True)
    ap.add_argument('--daywise-targets')
    ap.add_argument('--store-targets')
    ap.add_argument('--store-targets-sheet')
    ap.add_argument('--compliance')
    ap.add_argument('--index')
    ap.add_argument('--orders-dir', help='folder with nps_raw.json + order_details.csv.gz (default data/shopify_orders)')
    a = ap.parse_args()
    if a.orders_dir:
        global ORDERS_DIR
        ORDERS_DIR = a.orders_dir

    all_targets = {}
    if os.path.exists(TARGETS_PATH):
        with open(TARGETS_PATH, encoding='utf-8') as f:
            all_targets = json.load(f)
    if a.daywise_targets:
        month, daywise = load_daywise_targets(a.daywise_targets)
        t = all_targets.setdefault(month, {})
        for store, v in daywise.items():
            t.setdefault(store, {}).update(v)
        if a.store_targets:
            sheet = a.store_targets_sheet or MONTHS[int(month[5:]) - 1]
            for store, v in load_store_targets(a.store_targets, sheet).items():
                if store in t:
                    t[store].update(v)
        with open(TARGETS_PATH, 'w', encoding='utf-8') as f:
            json.dump(all_targets, f, separators=(',', ':'), sort_keys=True)
        print(f'  targets loaded for {month}: {len(t)} stores')
    elif a.store_targets:
        raise SystemExit('--store-targets needs --daywise-targets (it says which month the targets are for)')

    df = load_sales_csv(a.sales)
    df = df[df['POS location name'].isin(REGION_MAP.keys())]
    days = sorted(df['Day_str'].unique())
    last_day = datetime.date.fromisoformat(days[-1])
    month = days[-1][:7]
    d_in = calendar.monthrange(last_day.year, last_day.month)[1]
    d_el = last_day.day
    targets = all_targets.get(month)
    if not targets:
        raise SystemExit(f'No targets for {month} in data/briefing_targets.json -- load them once with '
                         '--daywise-targets and --store-targets')

    with open(a.html, encoding='utf-8') as f:
        content = f.read()
    try:
        prev_stores = extract_const(content, 'BRIEFING_DATA').get('stores', {})
    except Exception:
        prev_stores = {}
    compliance = load_compliance(a.compliance) if a.compliance else {}
    index_path = a.index or os.path.join(os.path.dirname(os.path.abspath(a.html)), 'index.html')
    ctx = load_index_context(index_path)
    footfall = load_footfall(month)
    month_nps, month_audit = load_audit_scores(month)
    nps_label = month_nps.pop('_label', None)

    stores, subs = {}, {}
    for store in sorted(targets):
        sub = df[df['POS location name'] == store]
        if sub.empty:
            print(f'  [skip] {store}: has targets but no sales this month -- no briefing')
            continue
        audit = compliance.get(store) or month_audit.get(store) or (prev_stores.get(store) or {}).get('audit')
        stores[store] = build_store(store, sub, targets[store], footfall.get(store, {}), ctx, last_day, d_el, d_in, audit)
        subs[store] = sub
        if nps_label:
            # the report card has this month's survey: use it, and show nothing rather than an
            # older month's score for a store with no responses yet
            got = month_nps.get(store)
            stores[store]['nps'] = got['score'] if got else None
            stores[store]['npsMeta'] = {'label': nps_label, 'n': got['n'] if got else 0}

    sty_scores = load_stylist_scores(month)
    store_fit, misses = load_store_fit_and_misses(month)
    audit_name = lambda st: NPS_STORES.get(st, st)
    ltr_base = load_ltr_base(month, df)
    for store, v in stores.items():
        v['ltrBase'] = ltr_base.get(store)
        v['repCustomers'] = int(subs[store].loc[subs[store]['Segment'] == 'returning', 'Customer ID'].nunique())
        build_plan(store, v, d_el, d_in, audit_name(store), sty_scores, store_fit, misses, MONTHS[int(month[5:]) - 1])
    if not sty_scores:
        print('  [note] no per-reply NPS / order details in data/shopify_orders: stylist NPS and fit left blank')

    returns = load_returns(index_path, month)
    watch = None
    if returns:
        through, net_rate, flagged = returns_watch(stores, subs, returns, last_day)
        if net_rate is not None:
            net_cn = next((v['returns']['netCnRate'] for v in stores.values() if 'returns' in v), 0)
            watch = {'through': through['refund'], 'cnThrough': through['cn'], 'netRate': round(net_rate, 4), 'netCnRate': net_cn,
                     'refundLimit': REFUND_LIMIT, 'stores': flagged}

    payload = {
        'generatedAt': datetime.datetime.now().isoformat(timespec='seconds'),
        'returnsWatch': watch,
        'lastSalesDay': last_day.isoformat(),
        'briefingFor': (last_day + datetime.timedelta(days=1)).isoformat(),
        'daysElapsed': d_el, 'daysRemaining': d_in - d_el, 'daysInMonth': d_in, 'stores': stores,
    }
    content = replace_const(content, 'BRIEFING_DATA', json.dumps(payload))
    with open(a.html, 'w', encoding='utf-8') as f:
        f.write(content)
    syntax_check_html_js(a.html)
    no_focus = [s for s, v in stores.items() if not v['today']['focus']]
    print(f"OK. {a.html}: {len(stores)} stores through {last_day} ({d_in - d_el} days left); "
          f"{len(no_focus)} with no focus item; briefing for {payload['briefingFor']}.")
    print(f"  NPS {nps_label or 'from index.html'}: {sum(1 for v in stores.values() if v.get('nps') is not None)} stores; "
          f"audit score from the report card: {sum(1 for s in stores if s in month_audit and s not in compliance)} stores.")
    if watch:
        print(f"  refunds through {watch['through']}, CN through {watch['cnThrough']}: flagged when refunds > {REFUND_LIMIT * 100:.1f}% or CN > all-store "
              f"{watch['netCnRate'] * 100:.1f}%; {len(watch['stores'])} stores called out: "
              + (', '.join(f"{s} (refund {stores[s]['returns']['refundRate'] * 100:.1f}%, CN {stores[s]['returns']['cnRate'] * 100:.1f}%)"
                           for s in watch['stores']) or 'none'))
    else:
        print(f"  no refund/CN data for {month} in index.html -- no refund/CN call-outs")


if __name__ == '__main__':
    main()
