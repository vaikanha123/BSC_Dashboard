"""
bsc_common.py — Shared constants and helper functions for the BSC dashboard pipeline.

This module has no side effects on import (safe to import from either update script,
or from an interactive session for one-off analysis). See BSC_Dashboard_Runbook.md
for the full narrative explanation of what these pieces mean and why they exist.
"""
import json
import os
import re
from collections import defaultdict

import pandas as pd


REGION_MAP = {
    'Ambience Vasant Kunj': 'North', 'DLF Midtown - Moti Nagar': 'North', 'Gurugram': 'North',
    'Khan Market': 'North', 'Mall of India, Noida': 'North', 'Select City': 'North', 'South Ex.': 'North',
    'Vegas Dwarka': 'North', 'Jaipur Store': 'North', 'Phoenix Palassio': 'North', 'Shakespearesarani': 'North',
    'Express Avenue': 'South', 'Indiranagar': 'South', 'Inorbit mall Hyderabad': 'South', 'Jayanagar': 'South',
    'Jubilee Hills': 'South', 'KNK Chennai': 'South', 'Kochi Store': 'South', 'LakeShore Mall': 'South',
    'Lavelle Road': 'South', 'Phoenix Marketcity, Whitefield': 'South', 'R.K. Salai': 'South',
    'Sarath City-Hyderabad': 'South',
    'Andheri': 'West', 'Inorbit Mall Malad West': 'West', 'Juhu Store': 'West',
    'Kalaghoda, Fort': 'West', 'Kemps Corner': 'West', 'Koregaon Park': 'West', 'Oberoi Mall Store': 'West',
    'Oberoi Sky City': 'West', 'Pali Hill, Bandra': 'West', 'Phoenix Marketcity Kurla': 'West',
    'Sindhu Bhavan Marg': 'West', 'Viviana Mall': 'West', 'PMC Viman Nagar Pune': 'West',
}
# Mall stores (everything else in REGION_MAP is high street). Used by Training Cohort 3, which tracks
# its high-street stylists on overall AOV and its mall stylists on repeat-customer AOV, each against
# the rest of the same store format. Gurugram is treated as high street and DLF Midtown as mall --
# both were Claude's reading of the store names (2026-10), not confirmed by Vaibhav. Keep in step
# with C3_MALL_STORES in index.html.
MALL_STORES = [
    'Ambience Vasant Kunj', 'DLF Midtown - Moti Nagar', 'Mall of India, Noida', 'Select City', 'Vegas Dwarka',
    'Phoenix Palassio', 'Express Avenue', 'Inorbit mall Hyderabad', 'LakeShore Mall',
    'Phoenix Marketcity, Whitefield', 'Sarath City-Hyderabad', 'Inorbit Mall Malad West', 'Oberoi Mall Store',
    'Oberoi Sky City', 'Phoenix Marketcity Kurla', 'Viviana Mall', 'PMC Viman Nagar Pune',
]
HS_STORES = [s for s in REGION_MAP if s not in MALL_STORES]

# Training Cohort 3 (training from October 2026, September baseline). Roster picked by Vaibhav in the
# "Cohort 3" Google Sheet on 2026-10-12 (Mustaq Ahmed Siraj dropped the same day; Kuldeep Sharma
# dropped 2026-10-14 after absconding). Split by the stylist's store format.
COHORT3_HS = ['navjot vegas', 'vijay kumar', 'mudasser maverick', 'vikash tiwari', 'adi qureshi',
              'naushad ahmed', 'mohammed abdul farhan', 'alisha a', 'rupini rupini', 'nimmy christapher']
COHORT3_MALL = ['konda swamy nitturi', 'abdul kadher', 'vijay baskar', 'firoz firoz', 'sahadat ali ahmed',
                'ritika rana', 'aziz sayeed', 'shilpa singh', 'kuldeep kanaujia',
                'saquib shaikh']

# City of each store. Used by Training Cohort 4, which is picked and compared on UPT against the
# stylist's own city (Viviana Mall is counted as Mumbai). Keep in step with C4_CITY in index.html.
CITY_MAP = {
    'Andheri': 'Mumbai', 'Inorbit Mall Malad West': 'Mumbai', 'Juhu Store': 'Mumbai', 'Kalaghoda, Fort': 'Mumbai',
    'Kemps Corner': 'Mumbai', 'Oberoi Mall Store': 'Mumbai', 'Oberoi Sky City': 'Mumbai',
    'Pali Hill, Bandra': 'Mumbai', 'Phoenix Marketcity Kurla': 'Mumbai', 'Viviana Mall': 'Mumbai',
    'Koregaon Park': 'Pune', 'PMC Viman Nagar Pune': 'Pune', 'Sindhu Bhavan Marg': 'Ahmedabad',
    'Ambience Vasant Kunj': 'Delhi NCR', 'DLF Midtown - Moti Nagar': 'Delhi NCR', 'Gurugram': 'Delhi NCR',
    'Khan Market': 'Delhi NCR', 'Mall of India, Noida': 'Delhi NCR', 'Select City': 'Delhi NCR',
    'South Ex.': 'Delhi NCR', 'Vegas Dwarka': 'Delhi NCR',
    'Jaipur Store': 'Jaipur', 'Phoenix Palassio': 'Lucknow', 'Shakespearesarani': 'Kolkata',
    'Indiranagar': 'Bengaluru', 'Jayanagar': 'Bengaluru', 'Lavelle Road': 'Bengaluru',
    'Phoenix Marketcity, Whitefield': 'Bengaluru',
    'Express Avenue': 'Chennai', 'KNK Chennai': 'Chennai', 'R.K. Salai': 'Chennai',
    'Inorbit mall Hyderabad': 'Hyderabad', 'Jubilee Hills': 'Hyderabad', 'Sarath City-Hyderabad': 'Hyderabad',
    'Kochi Store': 'Kochi', 'LakeShore Mall': 'Kochi',
}

# Training Cohort 4 (training from November 2026, September + October pooled as the baseline). A UPT
# cohort: picked in the "Cohort 4" Google Sheet (Selected = Yes, 2026-11-06) as stylists whose Sep-Oct
# UPT trailed their city's. Each stylist is scoped to the store the sheet lists (several also bill at
# a second store), and the cohort is compared with every other stylist at stores in its cities.
# Deborshi Dey (Shakespearesarani) was dropped 2026-11-06 as attrition, which took Kolkata out.
# Kaviya Palanisamy (Express Avenue) was dropped the same day at Vaibhav's call.
COHORT4 = {
    'rajesh nair': 'Inorbit Mall Malad West', 'deepak singh': 'Mall of India, Noida',
    'rohan singh': 'DLF Midtown - Moti Nagar',
    'anand dubey': 'Khan Market',
    'sushmita balakrishnan': 'KNK Chennai', 'samir ansari': 'Andheri',
    'tanvi kumari': 'Jaipur Store', 'lalit shrivastav': 'Khan Market',
}
COHORT4_CITIES = sorted(set(CITY_MAP[s] for s in COHORT4.values()))
COHORT4_STORES = [s for s in REGION_MAP if CITY_MAP[s] in COHORT4_CITIES]

# Do NOT add "Online", "Corporate Orders", etc. to this dict for ad-hoc scripts -- a store not
# present here is correctly treated as non-offline. Adding a catch-all entry was a real bug before
# (a truthy-check on REGION_MAP.get(store) wrongly counted Online revenue as offline).

MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']


def categorize(product_type, sku):
    """MTM vs RTW shirt split, used for the Category tab's revenue/unit breakdown.
    MTM = SKUs without a dash (BOMSH04CM00256) and the custom BOM-SHI-CU-* SKUs (made to measure
    from RTW-range fabrics; no size/colour variant, not in the stock report). Confirmed by Vaibhav
    2026-10-07 -- before that BOM-SHI-CU-* was counted as RTW by the dash rule."""
    pt = str(product_type).strip() if pd.notna(product_type) else ''
    if pt.lower() == 'shirt':
        sku = str(sku) if pd.notna(sku) else ''
        return 'RTW Shirt' if '-' in sku and not sku.strip().upper().startswith('BOM-SHI-CU-') else 'MTM Shirt'
    return pt if pt else 'Uncategorized'


SKU_CATEGORY_MAP_CSV = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'data', 'sku_category_map.csv')
_sku_category_map = None


def load_sku_category_map():
    """{SKU (upper) -> (Category, Sub-Category 1)} from the stock report's Base sheet; built by
    build_sku_category_map.py. Empty if the file is missing (the Category tab then stays flat)."""
    global _sku_category_map
    if _sku_category_map is None:
        _sku_category_map = {}
        if os.path.exists(SKU_CATEGORY_MAP_CSV):
            m = pd.read_csv(SKU_CATEGORY_MAP_CSV, dtype=str, keep_default_na=False)
            _sku_category_map = {s: (c, sc) for s, c, sc in zip(m['sku'], m['category'], m['sub_category_1'])}
    return _sku_category_map


def category_tree_pair(flat_category, sku):
    """(Category, Sub-Category 1) for a sales line. Stock SKUs come from the Base sheet; lines it
    doesn't know (custom shirts, shipping, alterations) fall back to the flat category."""
    hit = load_sku_category_map().get(str(sku).strip().upper()) if pd.notna(sku) else None
    if hit:
        return hit
    if flat_category == 'RTW Shirt':
        return ('RTW Shirts', 'Not in Base file')
    if flat_category == 'MTM Shirt':
        custom_rtw_fabric = str(sku).strip().upper().startswith('BOM-SHI-CU-')
        return ('MTM Shirts', 'MTM Shirt - BOM-SHI-CU SKUs' if custom_rtw_fabric else 'MTM Shirt - BOMSH SKUs')
    if flat_category in ('Shipping', 'Uncategorized', 'Gift Card'):
        return (flat_category, flat_category)
    return ('Other (not in Base file)', flat_category)


def build_cat_tree(df, value_cols=('Revenue', 'Qty')):
    """{Category: {Sub-Category 1: [revenue, units]}} for a prepared sales df."""
    tree = {}
    for (l1, l2), g in df.groupby(['CatL1', 'CatL2']):
        tree.setdefault(l1, {})[l2] = [round(float(g[c].sum()), 2) for c in value_cols]
    return tree


def build_cat_tree_by_region(df, value_cols=('Revenue', 'Qty')):
    """{Region: cat tree} with every non-store POS location (Online, Corporate Orders, Virtual
    Stylist, ...) under 'Online', for the Category tab's region filter."""
    region = df['POS location name'].map(REGION_MAP).fillna('Online')
    return {reg: build_cat_tree(g, value_cols) for reg, g in df.groupby(region)}


def build_cat_store(df, daily_key='Day_str', with_rev=True):
    """Compact per-store category data for the Category tab's store filter.

    Returns {'leaves': [[Category, Sub-Category 1], ...], 'days': {day: {store: flat list}}}.
    Each flat list is [leafIdx, revenue, units, leafIdx, revenue, units, ...] (revenue in whole
    rupees) or, with with_rev=False, [leafIdx, units, ...]. Leaf indexes point into 'leaves'.
    Kept flat and index-based because the nested-name form was ~4x larger."""
    leaves = sorted(set(zip(df['CatL1'], df['CatL2'])))
    idx = {l: i for i, l in enumerate(leaves)}
    leaf = pd.Series([idx[l] for l in zip(df['CatL1'], df['CatL2'])], index=df.index)
    agg = (df.assign(_leaf=leaf).groupby([daily_key, 'POS location name', '_leaf'])
             .agg(rev=('Revenue', 'sum'), qty=('Qty', 'sum')).reset_index())
    days = {}
    for day, store, lf, rev, qty in agg.itertuples(index=False, name=None):
        rev, qty = int(round(rev)), int(round(qty))
        if not rev and not qty:
            continue
        row = days.setdefault(str(day), {}).setdefault(store, [])
        row.extend([int(lf), rev, qty] if with_rev else [int(lf), qty])
    return {'leaves': [list(l) for l in leaves], 'days': days}


# Shopify renamed the 'Order or return' column to 'Order or sales reversal' (return rows now say
# 'reversal', order rows still 'order') from the Oct 30 2026 export on. Scripts keep the old name;
# read_sales_csv / prepare_sales_df map the new one onto it.
ORDER_COL = 'Order or return'
ORDER_COL_ALIASES = ('Order or sales reversal',)


def normalize_order_col(df):
    df = df.rename(columns={a: ORDER_COL for a in ORDER_COL_ALIASES})
    # From the Nov 2026 export on, Shopify groups the report by 'Hour' ("2026-11-01 17:00:00") instead of
    # 'Day'. Scripts keep using 'Day'; its first 10 characters are the date either way.
    if 'Day' not in df.columns and 'Hour' in df.columns:
        df = df.assign(Day=df['Hour'].astype(str).str[:10])
    return df


# Orders cancelled in full and left out of every sales figure (store, stylist, cohort, forecast,
# briefing). The sales export only keeps 'order' rows, and a cancellation arrives as 'reversal' rows,
# which every loader drops -- so without this a cancelled order would stay counted for good.
# Refunds/credit notes still come from the refund file. Add an order here when the user says it was
# cancelled; it is dropped from every day and month it appears in.
EXCLUDED_ORDERS = {
    'IND-459580': 'Kalaghoda, Fort, Nov 15 2026, Rs4.56L bespoke order, cancelled in full (user, 2026-11-16)',
}


def drop_excluded_orders(df):
    """Drop EXCLUDED_ORDERS rows from a raw or prepared sales df."""
    return df[~df['Order name'].isin(EXCLUDED_ORDERS)]


def read_sales_csv(path, usecols=None, **kw):
    """pd.read_csv for a Shopify sales export that accepts either name of the order/return column."""
    if usecols is not None:
        want = set(usecols)
        if ORDER_COL in want:
            want |= set(ORDER_COL_ALIASES)
        if 'Day' in want:
            want.add('Hour')
        kw['usecols'] = lambda c: c in want
    return normalize_order_col(pd.read_csv(path, **kw))


def load_sales_csv(path):
    """Load a Shopify sales export, filtered to order rows, with the standard derived columns."""
    return prepare_sales_df(pd.read_csv(path, low_memory=False))


def prepare_sales_df(df):
    """load_sales_csv's transforms, for a raw export already in memory (e.g. a month sliced out of
    a multi-year file)."""
    df = normalize_order_col(df)
    df = drop_excluded_orders(df[df['Order or return'] == 'order']).copy()
    df['Day_str'] = df['Day'].str[:10]
    # Revenue basis (since 2026-10-05, per Vaibhav): Gross sales + Taxes + Shipping charges. Keep
    # forecast.py's aggregate_sales() and index.html's handleFiles() on the same formula.
    df['Revenue'] = df['Gross sales'].fillna(0) + df['Taxes'].fillna(0) + df['Shipping charges'].fillna(0)
    df['POS location name'] = df['POS location name'].fillna('Online').str.strip()
    df['Category'] = df.apply(lambda r: categorize(r['Product type'], r['Product variant SKU']), axis=1)
    # Shipping is its own line ('Line type' = shipping: no product type, no stylist, qty 0) -- give it
    # its own row on the Category tab rather than burying it in Uncategorized.
    df.loc[df['Line type'] == 'shipping', 'Category'] = 'Shipping'
    pairs = [category_tree_pair(c, s) for c, s in zip(df['Category'], df['Product variant SKU'])]
    df['CatL1'] = [p[0] for p in pairs]
    df['CatL2'] = [p[1] for p in pairs]
    df['Segment'] = df['New or returning customer'].fillna('').str.strip().str.lower()
    df['Stylist'] = df['Assisting staff member name'].fillna('').str.strip()
    df['StylistNorm'] = df['Stylist'].str.lower()
    df['Qty'] = df['Quantity ordered'].fillna(0)
    # Staff-uniform orders: any order with a line whose product title contains "uniform". They are
    # billed at zero value, so they add a bill and units but no revenue and pull a stylist's AOV down.
    # Per Vaibhav (2026-10-12) they are left out of every stylist-level figure (Stylists tab, Training
    # Cohort tabs, tracker batches). Store-level totals still count them.
    is_uniform_line = df['Product title at time of sale'].fillna('').str.contains('uniform', case=False)
    df['UniformOrder'] = df['Order name'].isin(set(df.loc[is_uniform_line, 'Order name']))
    return df


def drop_uniform_orders(df):
    """A prepared sales df without staff-uniform orders (see prepare_sales_df)."""
    return df[~df['UniformOrder']]


def build_seed_days(df):
    """Build the SEED_DAYS dict (per-day store/category/stylist breakdown) from a loaded sales df."""
    seed_days = {}
    for dk, day_df in df.groupby('Day_str'):
        stores = day_df.groupby('POS location name')['Revenue'].sum().to_dict()
        bills = day_df.groupby('POS location name')['Order name'].nunique().to_dict()
        categories = day_df.groupby('Category')['Revenue'].sum().to_dict()
        categoryUnits = day_df.groupby('Category')['Qty'].sum().to_dict()
        storeUnits = day_df.groupby('POS location name')['Qty'].sum().to_dict()

        new_df = day_df[day_df['Segment'] == 'new']
        rep_df = day_df[day_df['Segment'] == 'returning']
        newRev = new_df.groupby('POS location name')['Revenue'].sum().to_dict()
        repRev = rep_df.groupby('POS location name')['Revenue'].sum().to_dict()
        newBills = new_df.groupby('POS location name')['Order name'].nunique().to_dict()
        repBills = rep_df.groupby('POS location name')['Order name'].nunique().to_dict()

        styl_df = day_df[(day_df['Stylist'] != '') & ~day_df['UniformOrder']]  # stylist figures skip uniform orders
        stylistRev = styl_df.groupby('Stylist')['Revenue'].sum().to_dict()
        stylistBills = styl_df.groupby('Stylist')['Order name'].nunique().to_dict()
        stylistUnits = styl_df.groupby('Stylist')['Qty'].sum().to_dict()

        stylistStoreRev, stylistStoreBills, stylistStoreUnits = {}, {}, {}
        for (styl, store), grp in styl_df.groupby(['Stylist', 'POS location name']):
            stylistStoreRev.setdefault(styl, {})[store] = float(grp['Revenue'].sum())
            stylistStoreBills.setdefault(styl, {})[store] = int(grp['Order name'].nunique())
            stylistStoreUnits.setdefault(styl, {})[store] = float(grp['Qty'].sum())

        # Repeat-customer slice of the per-stylist-per-store figures. Training Cohort 3's mall track is
        # measured on repeat-customer AOV only, so the dashboard needs this split per day.
        stylistRepStoreRev, stylistRepStoreBills, stylistRepStoreUnits = {}, {}, {}
        for (styl, store), grp in styl_df[styl_df['Segment'] == 'returning'].groupby(['Stylist', 'POS location name']):
            stylistRepStoreRev.setdefault(styl, {})[store] = float(grp['Revenue'].sum())
            stylistRepStoreBills.setdefault(styl, {})[store] = int(grp['Order name'].nunique())
            stylistRepStoreUnits.setdefault(styl, {})[store] = float(grp['Qty'].sum())

        seed_days[dk] = {
            'date': dk, 'stores': stores, 'bills': bills, 'categories': categories, 'categoryUnits': categoryUnits,
            'newRev': newRev, 'repRev': repRev, 'newBills': newBills, 'repBills': repBills,
            'stylistRev': stylistRev, 'stylistBills': stylistBills, 'storeUnits': storeUnits,
            'stylistStoreRev': stylistStoreRev, 'stylistUnits': stylistUnits,
            'stylistStoreBills': stylistStoreBills, 'stylistStoreUnits': stylistStoreUnits,
            'stylistRepStoreRev': stylistRepStoreRev, 'stylistRepStoreBills': stylistRepStoreBills,
            'stylistRepStoreUnits': stylistRepStoreUnits,
            'catTree': build_cat_tree(day_df),
            'catTreeRegion': build_cat_tree_by_region(day_df),
        }
    return seed_days


def month_key_from_date(v, current_month_fallback):
    """Parse a refund/CN 'Order Date'-style cell into a 'Mon-YYYY' key, falling back to the
    current month if the date can't be parsed (matches established handling of odd date formats)."""
    if v is None:
        return None
    if hasattr(v, 'year'):
        y = v.year
        return f"{MONTHS[v.month - 1]}-{y}" if 2020 <= y <= 2100 else None
    s = str(v).strip()
    m = re.match(r'(\d{1,2})[-\s]([A-Za-z]{3,9})[-\s](\d{4})', s)
    if m:
        y = int(m.group(3))
        if 2020 <= y <= 2100:
            mon = m.group(2)[:3].lower()
            mon_names_l = [mn.lower() for mn in MONTHS]
            if mon in mon_names_l:
                return f"{MONTHS[mon_names_l.index(mon)]}-{y}"
    return None


def mk_iso(mk):
    """'Oct-2026' -> '2026-10'."""
    mon, y = mk.split('-')
    return f"{y}-{MONTHS.index(mon) + 1:02d}"


def iso_from_date(v):
    """A refund/CN date cell as 'YYYY-MM-DD' (a date, or text like '18-Oct-2026'), else None."""
    if hasattr(v, 'year'):
        return v.strftime('%Y-%m-%d') if 2020 <= v.year <= 2100 else None
    m = re.match(r'(\d{1,2})[-\s]([A-Za-z]{3,9})[-\s](\d{4})', str(v or '').strip())
    mons = [mn.lower() for mn in MONTHS]
    if m and m.group(2)[:3].lower() in mons:
        return f"{m.group(3)}-{mons.index(m.group(2)[:3].lower()) + 1:02d}-{int(m.group(1)):02d}"
    return None


def store_top_orders(store_orders, n=3):
    """{store: {order: {reason: amt}}} -> {store: [[order, amt, main reason], ...]}, the store's
    n largest orders. The store briefing uses them to tell one large return from a pattern."""
    out = {}
    for store, orders in store_orders.items():
        tops = sorted(((o, sum(r.values()), max(r, key=r.get)) for o, r in orders.items()), key=lambda t: -t[1])[:n]
        out[store] = [[o, round(a, 2), why] for o, a, why in tops]
    return out


def refund_sheet_columns(ws):
    """Column indexes of a CX refund or credit-note sheet, found by header name, as keyword
    arguments for process_refund_sheet. The CX file's columns move between exports (the Nov 2026
    files dropped 'Customer Name', shifting everything left by one), so fixed positions break."""
    hdr = [str(c or '').strip().lower() for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]

    def find(*preds):
        return next((i for i, h in enumerate(hdr) if any(p(h) for p in preds)), None)

    cols = {
        'channel_idx': find(lambda h: h == 'channel'),
        'order_idx': find(lambda h: h == 'order id'),
        'store_idx': find(lambda h: h.startswith('pos location'), lambda h: h == 'store'),
        'cat_idx': find(lambda h: h == 'category'),
        'amount_idx': find(lambda h: h.startswith('item price'), lambda h: h.startswith('credit note amount'),
                           lambda h: h.startswith('refund amount')),
        'reason_idx': find(lambda h: h.startswith('reason for')),
        # Optional: older exports have no 'Date Processed'; rows then go to the current month.
        'date_idx': find(lambda h: h == 'date processed'),
    }
    # Optional too: the Dec 2026 CX file has no 'Channel'; process_refund_sheet then reads it off the store.
    missing = [k[:-4] for k, v in cols.items() if v is None and k not in ('date_idx', 'channel_idx')]
    if missing:
        raise ValueError(f"Sheet '{ws.title}' has no column for {missing}; header is {hdr}")
    return cols


def process_refund_sheet(ws, amount_idx, reason_idx, date_idx, current_month, cat_idx=6, channel_idx=0, store_idx=4,
                         order_idx=2):
    """Aggregate one refund or CN sheet (openpyxl worksheet) into the by-month structure baked
    into SEED_REFUNDS / SEED_CN. Get the column indexes from refund_sheet_columns() for CX files;
    the defaults are the Oct 2026 layout (with 'Customer Name' at index 1). date_idx may be None."""
    by_month = defaultdict(lambda: {
        'total': 0, 'onlineTotal': 0, 'storeTotal': 0, 'lineItems': 0, 'orders': set(),
        'byReason': defaultdict(float), 'byCategory': defaultdict(float), 'byStore': defaultdict(float),
        'byStoreCount': defaultdict(int), 'byStoreReason': defaultdict(lambda: defaultdict(float)),
        'storeOrders': defaultdict(lambda: defaultdict(lambda: defaultdict(float))),
        'byReasonOnline': defaultdict(float), 'byReasonOffline': defaultdict(float),
        'byCategoryOnline': defaultdict(float), 'byCategoryOffline': defaultdict(float),
        'through': None,
    })
    for row in ws.iter_rows(min_row=2, values_only=True):
        amt = row[amount_idx]
        # Some rows arrive as text like '₹4,490' (pasted, not typed) -- coerce to a number
        # instead of letting them crash the sum or silently dropping them.
        if isinstance(amt, str):
            cleaned = amt.replace('₹', '').replace('Rs.', '').replace('Rs', '').replace(',', '').strip()
            try:
                amt = float(cleaned) if cleaned else 0
            except ValueError:
                raise ValueError(f"Unparseable refund/CN amount {row[amount_idx]!r} in row {row}")
        if not amt:
            continue
        processed = row[date_idx] if date_idx is not None and date_idx < len(row) else None
        mk = month_key_from_date(processed, current_month) or current_month
        if channel_idx is not None:
            is_online = str(row[channel_idx] or '').strip().lower() == 'online'
        else:
            # No Channel column: the online rows carry 'Online' / 'Online Store' as the location;
            # a blank or '#N/A' location counts online, as blank-location ledger payouts do.
            loc = str(row[store_idx] or '').strip().lower()
            is_online = loc in ('', '#n/a', 'online', 'online store')
        # Reason codes show up inconsistently cased in the source file (both "FITS" and "fits"
        # appear across different exports) -- normalize to upper so they aggregate as one reason
        # instead of silently splitting into two, which would also throw off any month-over-month
        # comparison of reason mix.
        reason = row[reason_idx]
        # A number in the reason cell (a mis-pasted order number, Dec 2026 CN) is no reason.
        reason = reason.strip().upper() if isinstance(reason, str) and reason.strip() else 'Unspecified'
        category = (row[cat_idx] or 'Uncategorized').strip() if row[cat_idx] else 'Uncategorized'
        store = (row[store_idx] or '').strip() if row[store_idx] else ''
        order_id = row[order_idx] or ''
        m = by_month[mk]
        d = iso_from_date(processed)
        if d and d[:7] == mk_iso(mk) and (m['through'] is None or d > m['through']):
            m['through'] = d   # latest processed date in the month: what the store briefing rates against
        m['total'] += amt
        if is_online:
            m['onlineTotal'] += amt
        else:
            m['storeTotal'] += amt
        m['lineItems'] += 1
        if order_id:
            m['orders'].add(order_id)
        m['byReason'][reason] += amt
        m['byCategory'][category] += amt
        if store:
            m['byStore'][store] += amt
            m['byStoreCount'][store] += 1
            m['byStoreReason'][store][reason] += amt
            m['storeOrders'][store][order_id or '?'][reason] += amt
        if is_online:
            m['byReasonOnline'][reason] += amt
            m['byCategoryOnline'][category] += amt
        else:
            m['byReasonOffline'][reason] += amt
            m['byCategoryOffline'][category] += amt
    out = {}
    for mk, m in by_month.items():
        out[mk] = {
            'total': m['total'], 'onlineTotal': m['onlineTotal'], 'storeTotal': m['storeTotal'],
            'lineItems': m['lineItems'], 'orders': len(m['orders']),
            'byReason': dict(m['byReason']), 'byCategory': dict(m['byCategory']), 'byStore': dict(m['byStore']),
            'byStoreCount': dict(m['byStoreCount']),
            'byStoreReason': {st: dict(r) for st, r in m['byStoreReason'].items()},
            'byStoreTop': store_top_orders(m['storeOrders']),
            'byReasonOnline': dict(m['byReasonOnline']), 'byReasonOffline': dict(m['byReasonOffline']),
            'byCategoryOnline': dict(m['byCategoryOnline']), 'byCategoryOffline': dict(m['byCategoryOffline']),
            'through': m['through'],
        }
    return out


def find_refund_and_cn_sheets(wb):
    """Detect which sheet is refund vs CN by header content, not sheet name (names vary a lot:
    refund/CN, refund/cn, CN/refund, etc.)."""
    refund_sheet, cn_sheet = None, None
    for sn in wb.sheetnames:
        ws = wb[sn]
        header = [str(c or '') for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
        joined = '|'.join(header).lower()
        if 'reason for refund' in joined:
            refund_sheet = sn
        elif 'reason for credit note' in joined or 'credit note amount' in joined:
            cn_sheet = sn
    return refund_sheet, cn_sheet


def replace_const(content, const_name, new_json_str):
    """Replace a `const NAME = {...}` or `const NAME = [...]` block in an HTML file's inline JS
    with new JSON content, using brace/bracket matching (not a naive string replace, since these
    blobs can be hundreds of KB and contain nested braces)."""
    start_marker = f"const {const_name} = "
    start_idx = content.index(start_marker)
    val_start = start_idx + len(start_marker)
    open_ch = '[' if new_json_str.lstrip().startswith('[') else '{'
    close_ch = ']' if open_ch == '[' else '}'
    i = val_start
    depth = 0
    started = False
    while i < len(content):
        if content[i] == open_ch:
            depth += 1
            started = True
        elif content[i] == close_ch:
            depth -= 1
            if started and depth == 0:
                break
        i += 1
    end_idx = i + 1
    # consume up to the trailing semicolon so we don't leave a stray one behind
    j = end_idx
    while content[j] != ';':
        j += 1
    return content[:start_idx] + f"const {const_name} = " + new_json_str + content[j:]


def replace_baseline_key(content, key, new_json_str, insert_missing=False):
    """Replace one `  key: <value>,` line inside index.html's BASELINE object. Its keys are not
    top-level consts, so replace_const can't reach them; each value sits on a single line."""
    pattern = re.compile(r'^(\s*)' + re.escape(key) + r':\s*.*?,\s*$', re.MULTILINE)
    if not pattern.search(content):
        if not insert_missing:
            raise ValueError(f'BASELINE key {key!r} not found')
        # New key: add it as the first entry of the BASELINE object.
        marker = 'const BASELINE = {\n'
        i = content.index(marker) + len(marker)
        return content[:i] + f'  {key}: {new_json_str},\n' + content[i:]
    return pattern.sub(lambda m: f'{m.group(1)}{key}: {new_json_str},', content, count=1)


def last_year_baseline(month_key, history_csv='data/sales_history_daily.csv'):
    """Same-month-last-year totals for a 'Mon-YYYY' month, from the daily sales history the
    forecast keeps (same Gross sales + Taxes + Shipping charges basis). Returns the BASELINE.aug25 /
    aug25StoreRevenue pair -- those key names are historical; they hold "same month last year"."""
    mon, year = month_key.split('-')
    prefix = '%d-%02d' % (int(year) - 1, MONTHS.index(mon) + 1)
    h = pd.read_csv(history_csv)
    h = h[h['date'].str.startswith(prefix)]
    if h.empty:
        return None, None
    h = h.assign(region=h['loc'].map(REGION_MAP))
    off = h[h['region'].notna()]
    days = pd.Period(prefix).days_in_month
    ly = {'total': int(round(off['rev'].sum())), 'days': days,
          'region': {k: int(round(v)) for k, v in off.groupby('region')['rev'].sum().items()},
          # Online = every location outside REGION_MAP (Online, Virtual Stylist, Corporate Orders),
          # the dashboard's own definition; shown as a fourth row on the Region-wise tab.
          'online': int(round(h[h['region'].isna()]['rev'].sum()))}
    store_rev = {k: int(round(v)) for k, v in off.groupby('loc')['rev'].sum().items()}
    return ly, store_rev


def extract_const(content, const_name, is_array=False):
    """Inverse of replace_const: pull out and json.loads() a `const NAME = ...` block."""
    marker = f"const {const_name} = "
    start = content.index(marker)
    val_start = start + len(marker)
    open_ch, close_ch = ('[', ']') if is_array else ('{', '}')
    i = val_start
    depth = 0
    started = False
    while i < len(content):
        if content[i] == open_ch:
            depth += 1
            started = True
        elif content[i] == close_ch:
            depth -= 1
            if started and depth == 0:
                break
        i += 1
    return json.loads(content[val_start:i + 1])


def syntax_check_html_js(path):
    """Extract the last <script> block from an HTML file and check it's valid JS via Node.
    Raises if invalid; call this after every edit, before pushing."""
    import re
    import subprocess
    import tempfile

    with open(path, encoding='utf-8') as f:
        content = f.read()
    scripts = re.findall(r'<script>(.*?)</script>', content, re.DOTALL)
    js = scripts[-1]
    with tempfile.NamedTemporaryFile('w', suffix='.js', delete=False, encoding='utf-8') as tmp:
        tmp.write(js)
        tmp_path = tmp.name
    result = subprocess.run(['node', '--check', tmp_path], capture_output=True, text=True)
    if result.returncode != 0:
        raise RuntimeError(f"JS syntax check FAILED for {path}:\n{result.stderr}")
    return True


# ---- Established store-scoping overrides for individual stylists whose blended (all-store)
# totals are misleading because they've genuinely worked from different stores in different
# periods. Format: {stylist_name_lowercase: {month_key: store_name}}. Add new entries here if a
# similar situation is found for someone else -- don't build a one-off special case per person.
STORE_SCOPING_OVERRIDES = {
    'rahul yadav': {
        'jul': 'Andheri', 'aug': 'Andheri',
        'sep': 'Kemps Corner', 'oct': 'Kemps Corner', 'nov': 'Kemps Corner', 'dec': 'Kemps Corner',
        # extend forward month-by-month as needed; update if he moves again
    },
}


# ---- Store name normalization for the "Targets for <Mon>.xlsx" AOV-target file, whose Store
# column uses shorthand/alternate names instead of the canonical REGION_MAP keys. Confirmed with
# Vaibhav on 2026-09-09: "Sky City Borivali" = Oberoi Sky City, "Phoenix Lucknow" = Phoenix
# Palassio (Palassio mall is in Lucknow). Extend this if a future month's file renames a store
# again or adds a new one.
AOV_TARGET_STORE_MAP = {
    'Kalaghoda, Fort': 'Kalaghoda, Fort', 'Kemps Corner': 'Kemps Corner',
    'Pali Hill, Khar': 'Pali Hill, Bandra', 'Sindhu Bhavan Marg': 'Sindhu Bhavan Marg',
    'Koregaon Park': 'Koregaon Park', 'Andheri': 'Andheri', 'Juhu': 'Juhu Store',
    'Oberoi Mall': 'Oberoi Mall Store', 'PMC Kurla': 'Phoenix Marketcity Kurla',
    'Sky City Borivali': 'Oberoi Sky City', 'R.K. Salai': 'R.K. Salai', 'Lavelle Road': 'Lavelle Road',
    'Jubilee Hills': 'Jubilee Hills', 'Indiranagar': 'Indiranagar', 'Sharath City': 'Sarath City-Hyderabad',
    'Kochi': 'Kochi Store', 'PMC Whitefield': 'Phoenix Marketcity, Whitefield', 'Express Avenue': 'Express Avenue',
    'Jaipur': 'Jaipur Store', 'Select City Mall': 'Select City', 'Khan Market': 'Khan Market',
    'South Ex.': 'South Ex.', 'Gurugram': 'Gurugram', 'Shakespear Sarani': 'Shakespearesarani',
    'Phoenix Lucknow': 'Phoenix Palassio', 'Mall of India': 'Mall of India, Noida', 'Viviana Mall': 'Viviana Mall',
    'Inorbit Mall Malad West': 'Inorbit Mall Malad West', 'Inorbit mall': 'Inorbit mall Hyderabad',
    'Lakeshore mall': 'LakeShore Mall', 'Ambience Vasnt Kunj': 'Ambience Vasant Kunj',
    'Vegas Mall Dwarka': 'Vegas Dwarka', 'DLF Midtown': 'DLF Midtown - Moti Nagar', 'KNK Chennai': 'KNK Chennai',
    'PMC Viman Nagar Pune': 'PMC Viman Nagar Pune',
}


def scoped_stylist_metrics(df, stylist_name_lower, month_key):
    """Return (revenue, bills, units) for a stylist, applying any store-scoping override that
    applies to that month. df must already have Revenue/Qty/StylistNorm/POS location name columns
    (i.e. already passed through load_sales_csv)."""
    sub = df[df['StylistNorm'] == stylist_name_lower]
    override = STORE_SCOPING_OVERRIDES.get(stylist_name_lower, {})
    target_store = override.get(month_key)
    if target_store:
        sub = sub[sub['POS location name'] == target_store]
    rev = float(sub['Revenue'].sum())
    bills = int(sub['Order name'].nunique())
    units = float(sub['Qty'].sum())
    return rev, bills, units
