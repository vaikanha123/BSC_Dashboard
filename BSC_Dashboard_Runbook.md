# BSC Dashboard Update Runbook

Paste this entire document as your first message in a new chat, along with whatever new files you're sending (sales CSV, refund/CN Excel, etc.), and Claude should be able to pick up the update process without any other context.

---

## 1. What this is

Two live dashboards for Bombay Shirt Company retail performance, hosted on GitHub Pages:

- **Main dashboard**: `https://vaikanha123.github.io/BSC_Dashboard/` (file: `index.html`)
  Daily/MTD sales, targets, refunds & CN, category mix, region-wise, stylist-wise, and a Training Cohort tab.
- **Stylist tracker**: `https://vaikanha123.github.io/BSC_Dashboard/stylist-weekly-tracker.html`
  Detailed AOV/ASP/UPT tracking for two training batches, with a Batch 1 / Batch 2 selector at the top.

Both are single self-contained HTML files (data baked in as JS constants — no server, no database). Updating them means: parse new source files → recompute the relevant JS constants → push to GitHub.

## 2. GitHub access

```
Repo: https://github.com/vaikanha123/BSC_Dashboard.git
Token: NOT stored in this document or in git history on purpose (GitHub's own push
protection blocks commits containing a live token, correctly). Vaibhav will supply the
current token directly in the new chat when needed -- ask for it if it hasn't been given
yet, rather than reusing an old one from a previous conversation (it may have been rotated).
```

**Important:** another Claude session may be working on this same repo concurrently. Always `git pull` immediately before editing, and again immediately before pushing. If a push is rejected, fetch, merge (not overwrite), and retry — never force-push.

```bash
mkdir -p /home/claude/deploy && cd /home/claude/deploy
export GH_TOKEN="<paste the current token here, supplied fresh each session -- never hardcode it in a file that gets committed>"
if [ ! -d repo ]; then
  git clone "https://x-access-token:${GH_TOKEN}@github.com/vaikanha123/BSC_Dashboard.git" repo
fi
cd repo
git config user.email "dashboard-bot@bsc.local"
git config user.name "BSC Dashboard Bot"
git pull "https://x-access-token:${GH_TOKEN}@github.com/vaikanha123/BSC_Dashboard.git" main
# ... make edits ...
git add index.html stylist-weekly-tracker.html
git commit -m "Describe what changed"
git push "https://x-access-token:${GH_TOKEN}@github.com/vaikanha123/BSC_Dashboard.git" main
```

Rotate this token periodically for security; if this document is ever shared outside this immediate context, redact the token first.

## 3. Source files you'll receive, and their formats

**Sales CSV** — filename pattern `Sales_Data_Report_with_Stylist_Name_-_YYYY-MM-DD_-_YYYY-MM-DD.csv` (or without "with_Stylist_Name" for older exports). Key columns: `Day`, `Order name`, `Order or return`, `Line type`, `New or returning customer`, `POS location name`, `Product type`, `Product variant SKU`, `Assisting staff member name`, `Quantity ordered`, `Taxes`, `Shipping charges`, `Gross sales`. Revenue convention used throughout = `Gross sales + Taxes + Shipping charges` (changed from `Gross sales + Taxes` on 2026-10-05 at Vaibhav's instruction — do not switch to "Total sales" or plain "Gross sales" without explicit instruction, as this has been a recurring source of bugs before). The formula lives in three places that must stay identical: `prepare_sales_df()` in `scripts/bsc_common.py`, `aggregate_sales()` in `scripts/forecast.py`, and `handleFiles()` in `index.html`. Shipping arrives as its own order line (`Line type` = `shipping`: no product type, no stylist, quantity 0), so it adds to store / region / online / new-vs-repeat revenue and store AOV and shows as a `Shipping` row on the Category tab, but it never reaches any stylist figure — the stylist tracker, Training Cohort tabs and stylist tables are numerically unchanged by it. On 2026-10-05 `data/sales_history_daily.csv`, all `data/months/*.json` archives (Apr–Sep 2026) and the live `BASELINE` were regenerated on the new basis from the 2024-01-01→2026-09-24 export + the full September file; the forecast backtest was not re-run (offline shipping is ~0.1% of offline revenue). From the Nov-26 export on, Shopify groups the report by `Hour` (`2026-11-01 17:00:00`) instead of `Day`, and names the order column `Order or sales reversal`; `normalize_order_col()` in `bsc_common.py` maps both back (a `Day` column from the first 10 characters of `Hour`), so read sales files through `read_sales_csv` / `load_sales_csv` / `prepare_sales_df` rather than a bare `pd.read_csv`.

**Refund/CN Excel** — two sheets, one refund one CN (names/order vary: `refund`/`CN`, `refund`/`cn`, etc. — detect by header content, not sheet name). Columns (0-indexed): `Channel`(0), `Customer Name`(1), `Order ID`(2), `Order Date`(3), `POS Location / Store`(4), `Line Item`(5)... amount is column index 7, reason is index 9 for refunds / index 8 for CN, processed-date is index 10 for refunds / index 9 for CN, category is index 6. "Channel" = "Online" identifies online vs offline. **Since 2026-11-06 columns are found by header name** (`refund_sheet_columns()` in bsc_common.py: `Channel`, `Order ID`, `POS Location…`/`Store`, `Category`, `Item Price…`/`Credit Note Amount…`, `Reason for…`, optional `Date Processed`), because the November CX files ("refund - Nov*.xlsx") dropped `Customer Name` and shifted every column left; the indexes above are that function's October layout. A missing column now stops with an error naming it instead of loading shifted numbers.

**Finance refund ledger** (`Refund_Data_<range>.xlsx`, first seen 2026-10-14) — one row per refund payout (Order ID, region-coded Location, Refund Amount, GST, Payment gateway, Date, Reason), refunds only, no category. When the user picks it as the refund source, load it with `scripts/load_refund_ledger.py --ledger ... --cx <latest CX refund/CN file> --sales-history <Jan-to-date sales CSV> --month <Mon-YYYY>`: it replaces only that month of `SEED_REFUNDS` (CN stays from the CX file), maps locations via `LOCATION_MAP`, and splits each refund across categories from the CX file's line items or, failing that, the order's sales lines. For Oct 1–11 it held ₹8.97L / 135 orders vs the CX file's ₹6.78L / 122; orders refunded twice (RazorPay + CashGram) are printed as NOTEs for finance to confirm. The Oct 1–13 file changed layout (plain Order ID / Location / Amount / Payment gateway / Date / Ref / Reason header, some locations as plain store names, and from Oct 12 one row per line item) and added the CX credit-note sheet; the loader handles both layouts and loads `SEED_CN` from that sheet when it is present. The loader tags the month `source: 'ledger'`, which the Refunds & CN trend table uses to label the live month ("refund ledger" vs "CX refund file"). On 2026-10-16 the CX file "Refunds - Oct (3).xlsx" had caught up with finance (Oct 1–13: ₹10.30L / 157 vs the ledger's ₹10.48L / 159) and ran to Oct 15, so the user switched October refunds back to the CX file (loaded with `build_refund_cn` from update_main_dashboard.py, refunds and CN both). On 2026-10-19 the user switched October refunds back to the ledger, using an enriched Oct 1–18 ledger ("Refund Data 1-18 Oct - with reasons & products.xlsx": reasons, products, Category and Store added in columns O–U, plus a Checks sheet). That file came from matching each payout to the CX file's `refunds` + `Not made 1 -18 Oct` sheets, with the sales data as a fallback. The loader reads its right-hand block (the left-hand block is formulas with no cached values once re-saved), takes categories from the Category column (split by CX amounts, else equally) and Store for unmapped locations. `--cn-from-cx` loads `SEED_CN` from the `--cx` file, finding "Date Processed" by header because the Oct 1–18 CX file added helper columns before it. Result: refunds ₹14.29L / 221 orders, CN ₹28.89L / 492 orders. The ₹16,052 of likely double payouts (IND-432546, IND-433039) is still included because finance paid it. On 2026-10-22 the CX file "Refunds - Oct (4).xlsx" was ahead of the ledger (Oct 1–18: ₹15.76L / 237 orders vs ₹14.29L / 221) and ran to Oct 21, so the user switched October back to the CX file for refunds and CN (`--refund`): refunds ₹18.00L / 282 orders, CN ₹35.64L / 568 orders. "Refunds - Oct (5).xlsx" (Oct 23, through Oct 22) loaded the same way: refunds ₹20.10L, CN ₹36.51L. On 2026-10-26 the user shared the CX tracker as a Google Sheet ("REFUND & CN", id 1DzJW-7VCQKyV6k6hZY01K2T2nwZpK6cmzGLuJwejcQ8, tabs REFUND / Credit Note), read via the Sheets connector since it is not public. It has the CX columns up to the amount/refund method but no Reason or Date Processed. Those were filled per row from "Refunds - Oct (6).xlsx" (matched on order + line item + amount, then on order); rows not in that file (refunds 13 / ₹77.9K, CN 75 / ₹2.98L) load as reason "Unspecified" dated Oct 25. Result: refunds ₹21.25L / 315 orders, CN ₹41.51L / 681 orders.

**Finance MIS long-run refund/CN trend** (added 2026-10-14) — the Refunds & CN tab's "Longer trend from the finance MIS" chart reads `MIS_REFUND_CN` in index.html. Refresh it when a new monthly MIS arrives (e.g. "MIS - Oct 2026.xlsx"): `scripts/load_mis_refunds.py --html index.html --mis <file>`. It sums the per-store blocks of the "Revenue Info (FY26)"/"(FY27)" sheets (refunds & cancellations, GV/credit notes issued, Gross Revenue excl SDCD) into online (Online, Myntra, intl online) and offline (stores + Corporate Order, as in the MIS and the CX deck), and stops if they don't add up to the GRAND TOTAL block or a row label moved. Matches the CX deck (CX & L&D Review, slide 9) to the second decimal. Basis differs from the live tables (finance-booked, MIS gross revenue), so the page tells readers to compare within the chart.

**Targets Excel** — `Daywise_Targets_<Mon>-26.xlsx`, single sheet, columns: `POS location name`, `Date`, `New Revenue`, `Repeat Revenue`, `New orders`, `Repeat orders`. Target per store per day = New Revenue + Repeat Revenue. **From Oct-26 the file is wide instead** (`Daywise October target.xlsx`): `Sr. No., POS Location Name, Staff Name, <one column per date>, Total`, one row per stylist plus a `Store Total` row per store. `build_daily_targets()` detects the date-column header and takes the `Store Total` rows (it ignores the sheet's own `Total` column, which was stale for Kalaghoda in Oct). The quarter's `OND overall target.xlsx` (one sheet per month: Rev, New/Rep revenue, New/Repeat AOV, customers, conversion, footfall per store) is the monthly summary; its Oct `Rev` differed from the day-wise store totals for Shakespearesarani, Oberoi Sky City, Jaipur and PMC Viman Nagar, and the dashboard uses the day-wise file.

**NPS and fit assessment since 2026-12-17: the Bitespeed sheet** — "Bombay Shirts - NPS" (`1PkVCh4ILiRdBa6mykYqAjQxfpw45hhBuwO3F4f0pLSQ`, tab `Sheet1`, one row per WhatsApp button reply). It replaces the WebEngage sheet described in the next paragraph, whose last data is 25 Nov 2026; there are no replies for 26 Nov – 16 Dec. The outputs and pages below are the same; what differs: (1) **The answer decides the survey** (user's rule, 2026-12-23): Not likely / Neutral / Very likely = NPS, Not satisfied / Very satisfied = fit. So fit has no neutral answer from December on, and its score is very satisfied ÷ (very satisfied + not satisfied). (2) **Order match**: the sheet lists the surveyed order's products, so a reply goes to the customer's order (by email) that holds them; the D-3 rule only applies when none does. The sheet's "WorkFlow ID" is the Shopify order ID, which the sales report lacks. (3) **Pull** with the Sheets connector's `get_spreadsheet`: `includeGridData` true, ranges `Sheet1!A1:P20000`, fields `sheets.data.rowData.values.formattedValue`, `.effectiveValue`, `.userEnteredValue`. The bulky result is saved as a file, whereas a short `get_values` result is only shown in the chat. Then `scripts/update_nps.py --bitespeed-json <file> --sales <MTD csv>`, or `daily_refresh.py --nps-sheet <file>`. (4) Months with no reply in the sheet stay as stored, so Sep–Nov need no further pulls of the old sheet (`--sheet-json` still rebuilds them if ever needed).

**NPS, daily from the WhatsApp survey sheet (since 2026-10-20; replaces the NPS Excel below for store-wise NPS)** — Google Sheet "bombay_shirt_company_whatsapp_data" (`1U0-PZ33Tq2IICmv0_QCGUDHjrq5bLJG1qUMXVKC8cZU`, tab `Sheet1`, one row per WhatsApp button reply; campaign `~3fp3nn` = NPS, `~7sf91` = fit assessment). HO refreshes it about 10:15 each morning with data through the day before. It is not link-shared: pull it with the Google Sheets connector, `get_values` on `Sheet1!A1:M5000` (the result is too big to show, so it is saved as a JSON file), then `scripts/update_nps.py --sheet-json <that file> --sales <MTD csv>`, or pass `--nps-sheet <that file>` to `daily_refresh.py`. The scheduled task `bsc-daily-nps-refresh` (10:45 daily) does this on its own. **Every manually uploaded sales report must refresh NPS too (user instruction 2026-10-29):** pull the sheet first and run `daily_refresh.py --sales <csv> --nps-sheet <saved JSON> --nps-raw-out <main checkout>/data/shopify_orders/nps_raw.json`, commit store-audit.html with the rest, then push any new raw rows to the "BSC NPS Raw Data" sheet as the NPS task's step 5b does. Before about 10:15 the sheet still ends the day before last, so NPS may not change; the 10:45 task picks up the new day. The sheet has no store: each response goes to the POS location of the customer's latest order placed at least 7 days earlier (email match; else the latest order on or before the response), the same rule as the NPS_Fit_Assessment workbook; repeat answers for the same order keep only the latest. The email → orders history is git-ignored (`data/shopify_orders/customer_orders.csv.gz` in the main checkout, has emails) and grows with every `--sales` file. Writes `data/store_audit_nps.json` + the `nps` key of `data/store_audit_data.js` (store-audit.html, store-briefing.html; September 2026 is kept frozen from the survey-file build, which knew the true orders) and `SEED_NPS` in index.html for the dashboard's live month (per POS location, `Online`, overall over all responses incl. online; plus `range` and `responses`). **Since 2026-10-30** `SEED_NPS` also carries `counts` (per store [promoters, passives, detractors]) and `online` ({nps, responses} for Online + Corporate + Virtual Stylist); `overall`/`responses` are store responses only, pooled, and index.html's `groupNps()` pools counts for regions and store groups, so the main dashboard matches store-audit.html (older archives without counts fall back to the mean of store scores). The SM Cohort tab uses `SEED_NPS` against August when it is for the month shown. **Since 2026-10-26** the NPS data also carries `detail` (per store and month, one `[slot, date, order, phone, products]` row per counted reply; Sep from the survey workbook's Data tab via `build_store_audit.py --nps`, later months from `raw_rows()` on each `update_nps.py` run). On store-audit.html, clicking a promoter / passive / detractor count (NPS card or NPS tile) lists those replies' order number, phone and products. **Since 2026-10-28 the fit assessment runs the same way**: `update_nps.py` also builds `~7sf91` (Very satisfied / Neutral / Not satisfied, same store match and repeat rule) into `data/store_audit_fit.json` and the `fit` key of `store_audit_data.js`; September is frozen from the survey workbook's fit rows (`build_store_audit.py --nps` writes both files). store-audit.html shows a Fit score tile, a Fit assessment card with click-through lists, and Fit columns in the region and all-stores tables. Fit score = very satisfied ÷ all fit replies; same 70 / 50 colour bands as NPS. The user chose to show full phone numbers on the public page, knowing the repo and Pages site are public.

**Raw NPS Google Sheet (since 2026-10-23)**: "BSC NPS Raw Data" (`1Onp1uthQPg6rxDqcaoZ4uSD_bGeo7GOrirjTMeGjW28`, in the user's Drive, private) has one tab per month ("Oct 2026", …) with one row per WhatsApp NPS reply: response date/time (IST), customer name, email, phone, answer, NPS group, whether it counts toward NPS (an older answer to the same order does not), matched order and order date, store, region, sales channel, stylist, products, product types, units and the order's total sales. `update_nps.py --raw-out <json>` writes these rows for the dashboard's live month. It takes products and stylists from a second git-ignored cache, `data/shopify_orders/order_details.csv.gz`, which is fed by `--sales`/`--seed` like the order history (seeded from the 2025 and Jan–Oct 13 2026 "with Stylist Name" reports). `scripts/nps_raw_push.py plan|commit` keeps the daily write small: it writes only rows that changed since the last push, normally just the new day's replies. The Sheets connector writes USER_ENTERED, so phones go out as `'+91…` to stay text. `bsc-daily-nps-refresh` step 5b does the push. A "Master" (factory tailor) is not in any source this pulls from; "Stylist" is the POS assisting staff member.

**NPS Excel** — sheet named like `Final Pivto` or similar; the SECOND table within the sheet (starting a few rows down) has store name, NPS as a decimal fraction (multiply by 100), respondent counts. Look for a "Grand Total" row for the overall figure.

## 4. Region map (used throughout both dashboards)

```python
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
# Any store NOT in this dict (e.g. "Online", "Corporate Orders", "Virtual Stylist") is treated as
# non-offline / excluded from region rollups. Never add a broad "Online": "Online" style entry to
# this dict for ad-hoc analysis scripts — that was a real bug earlier (a truthy-check on
# REGION_MAP.get(store) wrongly included Online revenue in "offline" totals).
```

Category logic (MTM vs RTW shirt split):
```python
def categorize(product_type, sku):
    pt = str(product_type).strip() if pd.notna(product_type) else ''
    if pt.lower() == 'shirt':
        sku = str(sku) if pd.notna(sku) else ''
        return 'RTW Shirt' if '-' in sku else 'MTM Shirt'
    return pt if pt else 'Uncategorized'
```

## 5. Main dashboard data pipeline (`SEED_DAYS`, `DAILY_TARGETS`, `SEED_REFUNDS`, `SEED_CN`)

`SEED_DAYS` is rebuilt **fresh each month** (do not accumulate prior months' days in it — that's what makes it a month-transition, not just a daily update). Each date key holds: `stores`, `bills`, `categories`, `categoryUnits`, `newRev`, `repRev`, `newBills`, `repBills`, `stylistRev`, `stylistBills`, `storeUnits`, `stylistStoreRev`, `stylistUnits`, `stylistStoreBills`, `stylistStoreUnits` (the last three are per-stylist-per-store breakdowns, needed for correct store/region filtering and for the store-scoping overrides below).

**Month transition checklist** (do this whenever a new month's first file arrives):
0. **Archive the closing month first.** Load its final refund/CN file into the live page as usual, then run `scripts/month_archive.py snapshot --html index.html`. That writes `data/months/<YYYY-MM>.json` (days, baselines, targets, refunds/CN, NPS exactly as shown) and adds it to `ARCHIVE_MONTHS`, which feeds the month dropdown in the header. Skip this and the month disappears from the dropdown once step 1 overwrites it. Commit `data/months/` with the HTML.
1. Replace `SEED_DAYS` entirely with the new month's data only.
2. Replace `DAILY_TARGETS` with the new month's target file (`--targets`), and refresh `TARGETS` (`month_target` / `weekday_target` / `weekend_target` per store) from it: the forecast page shows `month_target` as each store's target. `update_main_dashboard.py` does not write `TARGETS`; set it by hand from the new `DAILY_TARGETS`: month = sum of the days, weekday / weekend = mean of the Mon–Fri / Sat–Sun days (this reproduces Oct-26 exactly). Nov-26's day-wise targets came as a Google Sheet, "Stylist-KPI Sheet" (id `152OvDDKJ6CoME_t1-mu7muSpm3zAWm8YdVzPKdGz8aQ`), tab "Nov 26", in the same wide layout with `DD/ MM/ YYYY` text headers; it was pulled with the Sheets connector and written to an xlsx with real date headers for `--targets`, `update_sm_cohort.py` and `update_store_briefing.py`. In it, Kemps Corner's and Select City's Store Total rows (₹1.34Cr, ₹42L) were well above both their stylist rows (₹95L, ₹29.3L) and the OND monthly sheet (₹95L, ₹28L); at Vaibhav's call (2026-11-04) Kemps uses the sum of its stylist rows instead, day by day (the Store Total rows in the xlsx were overwritten before loading). The same day, the Store Pulse cross-check showed Gurugram, Khan Market and Select City on different day-wise targets that sum to the OND sheet (₹52L, ₹44L, ₹28L vs the sheet's ₹50L, ₹40L, ₹29.3L); Vaibhav chose to match Store Pulse, so those three Store Total rows carry the page's day-wise values. All 35 stores then matched the page (network ₹13.91Cr). Stylist rows were left as the sheet has them, so for those three the stylist targets no longer add up to the store's. Each month, run `crosscheck_store_pulse.py` after loading targets and check Store Total rows against the stylist rows and the OND sheet. **Standing rule (Vaibhav, 2026-12-03): every month the dashboard targets come from this sheet** (https://docs.google.com/spreadsheets/d/152OvDDKJ6CoME_t1-mu7muSpm3zAWm8YdVzPKdGz8aQ, the month's tab, e.g. "Dec 26"). Pull it with the Sheets connector and write `Downloads/Daywise <Mon> 26 target.xlsx` (real date headers) for `--targets`, `update_sm_cohort.py` and `update_store_briefing.py`. Where a store's Store Total row is blank, the store target = the sum of its stylist rows (Dec-26: blank for 32 of 35 stores; the stylist sums are round monthly figures). Dec-26 specifics: "Viviana Store" rows = Viviana Mall; Mall of India had only a Dec 1-7 Store Total and no stylist values, so Dec 8-31 continue the sheet's 1.2L weekday / 1.6L weekend pattern (Rs40.4L vs OND Rs40L); Vijay Baskar's row sits in the R.K. Salai block but is labelled (and bills at) Express Avenue. Bill / AOV / conversion targets still come from the OND workbook's month sheet. Where the sheet and OND disagree on a store's month total, the sheet wins (Dec-26: Andheri, Express Avenue, Juhu, Kalaghoda, Kemps, Koregaon Park, Oberoi Sky City, Kurla, R.K. Salai, Viviana differ).
3. Replace `SEED_REFUNDS`/`SEED_CN` with the new month (current-month key like `Sep-2026`) once its first refund file arrives; until then the tab says no data is uploaded for the month. Pass the closed month's final refund file as `--prev-month-refund ... --prev-month-key Sep-2026` so `PREV_MONTH_REFUND_CN` rolls forward.
4. Rebuild the **`prevMonth*`** baseline constants (`prevMonthStoreAOV`, `prevMonthStoreUPT`, `prevMonthCategory`, `prevMonthCategoryUnits`, `prevMonthDailyRegion`, `prevMonthDailyCategoryUnits`) from the *just-closed* month's complete data — these drive all "vs last month" comparisons (Store-wise, Category, Region-wise daily trend). These are generically named (not `july26...` or `aug26...`) specifically so this step is a pure data swap, no code changes needed.
4b. Add the closed month to `priorClosedMonths` for both cohorts in `COHORT_CONFIGS` (a `<MON>_CLOSED_COHORT1/2` const pooled from the tracker's `BATCHn_RAW[].<mon>` / `BATCHn_REST_POOLED.<mon>`), and add the new month to the stylist tracker (see "Tracker's period selector" below).
4d. Online target: `ONLINE_DAILY_TARGETS` in `index.html` (date -> rupees) is the online team's daily revenue expectation, from the "Daily Expectation - Online" Google Sheet (https://docs.google.com/spreadsheets/d/1np4lnBHNvEWrESaWicB1TCkT9Le9ZlvsOa1oJWfX3KE, one tab per month, e.g. "Oct-26 Daily Expectations"; Date + Total Rev columns). Online = every POS location outside `REGION_MAP` (Online, Virtual Stylist, Corporate Orders); the sheet's own actuals match this within ~2%. Load the new month's dates by hand; until then the Daily trend tab hides online target/ach% for that month.
4c. SM Cohort tab: the baseline is always August (the batch started in September on the basis of August performance), so the AOV columns show the month selected vs August, pooled from the fixed `AUG_SM_SALES_BYSTORE` constant (per-store Aug revenue + bills from `data/months/2026-08.json`) — nothing to move at a month transition. NPS and audit columns are fixed constants (`AUG_/SEP_NPS_BYSTORE`, `AUG_/SEP_AUDIT_BYSTORE`), still Aug vs Sep as of Oct-26; move them on when a newer NPS file / compliance sheet arrives. `SEED_NPS` carries a `month` tag, and the Overview card labels it while it is older than the month shown; `--nps` rewrites it without the tag.
5. The Training Cohort tab's July baseline (`JULY_COHORT_BASELINE`, `JULY_STYLIST_DETAIL`) is **fixed and does not change** on month transitions — it's the training program's permanent reference point, not a rolling comparison.
6. The "vs last year" baseline (`BASELINE.aug25` / `aug25StoreRevenue` -- historical key names, they hold the *same month last year*) is refreshed automatically by `--new-month` from `data/sales_history_daily.csv`. (`--new-month` writes the `prevMonth*` keys inside `BASELINE` via `replace_baseline_key`; before 2026-10-01 it called `replace_const` for them, which would have failed because they are not top-level consts.)

**Month dropdown / past months.** The page shows the month picked in the header, defaulting to the live month (the newest `SEED_DAYS` day), never the calendar month, so it doesn't go blank on the 1st. Past months are `data/months/*.json` files fetched on demand. Apr-Aug 2026 were backfilled with `month_archive.py build` from the full history export. Target sources: Apr/May = Q1 monthly targets spread evenly per day, Jun = Daywise Targets Jun-26, Jul = none on file (actuals only), Aug = git `3140ce4`. Refund/CN data only from Jul-2026 (older exports use other layouts). Training/SM Cohort tabs are hidden for past months (live programmes, fixed baselines).

## 6. Training Cohort tab (main dashboard) + Stylist Tracker — established conventions

- Revenue basis is **Gross Sales + Taxes + Shipping charges** everywhere, consistently, on both dashboards (shipping lines carry no stylist, so stylist-level figures are the same as Gross Sales + Taxes — see section 3). (There was a whole incident where the tracker briefly used pure Gross Sales while the main dashboard used Gross+Taxes — always keep these matched.)
- Comparison numbers between the two dashboards are **pooled** (sum revenue ÷ sum bills across the whole cohort), not a simple average of each stylist's individual AOV. A separate "% of stylists individually improved" stat also exists on both — that one *is* a simple per-stylist headcount. Don't conflate the two.
- **Rest of Network** = everyone NOT in the relevant cohort (Batch 1 excludes Batch 1 members; Batch 2 excludes Batch 2 members — these are computed independently, not nested).

### Cancelled orders are left out of every figure (since 2026-11-16)

- Every loader keeps only `order` rows. A cancellation arrives as `reversal` rows on the day it is cancelled, so it is dropped too, and a cancelled order would otherwise stay counted as a sale for good.
- When the user says an order was cancelled in full, add it to `EXCLUDED_ORDERS` in `scripts/bsc_common.py` (order name → a short note), then rerun the refresh. `prepare_sales_df` (dashboard, tracker, SM cohort, briefing, West MTD) and `forecast.py`'s `aggregate_sales` drop it from every day and month. Store totals, bills, units and stylist figures all lose it.
- First case: IND-459580, Kalaghoda, Fort, Nov 15 2026, a ₹5.41L bespoke order (21 units, Mohammed Ammar).

### Staff-uniform orders are left out of stylist figures (since 2026-10-12)

- An order is a uniform order if any line's "Product title at time of sale" contains "uniform". They are billed at zero value: no revenue, but a bill and units, which pulls a stylist's AOV down.
- `prepare_sales_df` flags them (`UniformOrder`). `build_seed_days` leaves them out of every per-stylist field in `SEED_DAYS` (Stylists tab and all Training Cohort tabs), and `update_tracker.py` drops them before updating any batch.
- Store-level figures (revenue, bills, AOV, store briefing, SM Cohort) still count them. Revenue is unaffected either way.
- Cohort 3's August and September figures were rebuilt without them. Batch 1 and 2's closed months (Jul, Aug, Sep) were not, so their October figures exclude uniform orders while their baselines include the handful there were (2 in September across both batches).
- The in-browser CSV upload (`handleFiles`) does not apply this filter.

### Training Cohort 3 (added 2026-10-12): two tracks, high street and mall

- 20 stylists picked by Vaibhav (Google Sheet "Cohort 3"; Kuldeep Sharma dropped 2026-10-14 after absconding), training from October 2026, **September baseline**. Roster lives in `scripts/bsc_common.py` (`COHORT3_HS`, `COHORT3_MALL`) and is mirrored in `index.html` (`TRAINING_COHORT_3_HS` / `_MALL`).
- **High street (10):** overall AOV / ASP / UPT, compared with every other stylist's bills at high-street stores.
- **Mall (10):** **repeat-customer bills only**, compared with every other stylist's repeat bills at mall stores. Every `BATCH3MALL_*` figure in the tracker and every number in the mall section of the main dashboard excludes new customers.
- Mall vs high street is `MALL_STORES` in `bsc_common.py` (mirrored as `C3_MALL_STORES` in `index.html`); everything else in `REGION_MAP` is high street. Gurugram = high street and DLF Midtown = mall were Claude's reading of the store names, not confirmed.
- Main dashboard: the "Training Cohort 3" tab calls the shared `renderTrainingCohort` twice (`COHORT_CONFIGS.cohort3hs`, `cohort3mall`). The repeat split comes from three per-day `SEED_DAYS` fields, `stylistRepStoreRev` / `Bills` / `Units`, written by `build_seed_days`. Days loaded through the in-browser CSV upload do not carry them, so the mall track only fills from the scripted refresh.
- Tracker: two extra options in the batch dropdown (`BATCHES` table), data in `BATCH3HS_RAW` / `BATCH3MALL_RAW` and their `_REST_POOLED`. `update_tracker.py` refreshes them on every run (`update_cohort3`).
- At the October to November transition, add October to `priorClosedMonths` for both cohort 3 configs, the same way as cohorts 1 and 2.

### Training Cohort 4 (added 2026-11-06): UPT, against the stylist's city

- 8 stylists of the 10 (Deborshi Dey, Shakespearesarani, dropped 2026-11-06 as attrition; Kaviya Palanisamy, Express Avenue, dropped the same day) marked Selected = Yes in the Google Sheet "Cohort 4" (`1QD9bCgUbPPoUZJvqRI63fSZvF86Q4i9M9uv3s8Q3u-c`), picked because their Sep–Oct UPT trailed their city's. Training from November 2026; the **baseline is September + October pooled** (period key `sepoct`), which reproduces the sheet's `upt` column exactly.
- Each stylist counts **only at the store the sheet lists** (`COHORT4` in `scripts/bsc_common.py`, mirrored as `C4_STORE` in `index.html`). Several bill at a second store too (Lalit Shrivastav has more Sep–Oct bills at Select City than at Khan Market), and those bills are left out.
- Comparison group: every other stylist at stores in the cohort's four cities (Mumbai, Delhi NCR, Chennai, Jaipur; Kolkata left with Deborshi), from `CITY_MAP` in `bsc_common.py` (Viviana Mall = Mumbai). Per stylist, also the other stylists in their own city. The sheet's city UPT included the cohort itself; ours leaves it out, so it runs a little higher.
- Main dashboard: "Training Cohort 4" sub-tab, `COHORT_CONFIGS.cohort4` through the shared `renderTrainingCohort` with `primaryMetric: 'upt'` (UPT first, the impact card as extra units valued at the cohort's ASP, daily UPT trend) and a per-stylist city table (`cityStores` / `cityBaseline`). Baselines: `SEPOCT_COHORT_BASELINE_4`, `SEPOCT_STYLIST_DETAIL_4`, `SEPOCT_CITY_BASELINE_4`.
- Tracker: batch `batch4`, data in `BATCH4_RAW`, `BATCH4_REST_POOLED` and `BATCH4_CITY_REST` (per city, rest of city). `update_tracker.py` refreshes the live month on every run (`update_cohort4`); a month with no bills at the stylist's store is stored as `null`. It only offers the `sepoct-nov` period and `c4nov` growth filter (`ONLY_OPTIONS`), hidden for every other batch.
- `verify_cohort_match.js` also checks Cohort 4: bills and units must match exactly between the two pages for the cohort and the rest.
- At the November to December transition: add a `NOV_CLOSED_COHORT4` to `cohort4.priorClosedMonths` (from `BATCH4_RAW[].nov` / `BATCH4_REST_POOLED.nov`), and give the tracker a `sepoct-dec` period (plus Nov / Dec columns in the `sepoctBaseline` branches of `renderHeader`, `sortValue`, `renderTable` and `openPanel`).

### Store-specific overrides (`STORE_SPECIFIC_STYLISTS` on main dashboard, same logic replicated per-stylist in the tracker's RAW data)

**Rahul Yadav** is the one standing override, because he's genuinely worked from different stores in different months and his blended (all-stores) total was misleading:
- July and August: scoped to **Andheri** only (his base at the time)
- September onward: scoped to **Kemps Corner** only (he moved)
- His July baseline in `JULY_STYLIST_DETAIL`/tracker's `jul` field should be the **Andheri-only** figures: AOV ₹11,300, ASP ₹4,022, UPT 2.81 (42 bills, ₹4,74,612 revenue). Recompute Andheri-only for any month where he's still store-scoped; recompute Kemps-Corner-only for September onward.
- If any other stylist is later found to have a similar multi-store misattribution problem, add them to this same override dict — don't build a one-off special case each time.

### Batch 1 roster — 42 stylists, July baseline (fixed)

```json
[
  {
    "name": "ABHISHEK KUMAR",
    "store": "Gurugram",
    "region": "North",
    "priority": "P2"
  },
  {
    "name": "Abhishek Shukla",
    "store": "Oberoi Sky City",
    "region": "West",
    "priority": "P2"
  },
  {
    "name": "adnan zeri",
    "store": "Pali Hill, Bandra",
    "region": "West",
    "priority": "Aug AOV ok"
  },
  {
    "name": "Anas Asif Palwala",
    "store": "Pali Hill, Bandra",
    "region": "West",
    "priority": "Aug AOV ok"
  },
  {
    "name": "Anil Kumar",
    "store": "Phoenix Marketcity, Whitefield",
    "region": "South",
    "priority": "P2"
  },
  {
    "name": "Anjali Rana",
    "store": "Phoenix Marketcity, Whitefield",
    "region": "South",
    "priority": "P2"
  },
  {
    "name": "arif shaikhh",
    "store": "Kalaghoda, Fort",
    "region": "West",
    "priority": "P1"
  },
  {
    "name": "Arslaan Yousufi",
    "store": "Jubilee Hills",
    "region": "South",
    "priority": "P0"
  },
  {
    "name": "Azharuddin Khan",
    "store": "Oberoi Mall Store",
    "region": "West",
    "priority": "P1"
  },
  {
    "name": "Deborshi Dey",
    "store": "Shakespearesarani",
    "region": "North",
    "priority": "P1"
  },
  {
    "name": "Deepak Singh",
    "store": "Mall of India, Noida",
    "region": "North",
    "priority": "P2"
  },
  {
    "name": "Hiten zakhariya",
    "store": "Sindhu Bhavan Marg",
    "region": "West",
    "priority": "P0"
  },
  {
    "name": "inderjit singh",
    "store": "Oberoi Sky City",
    "region": "West",
    "priority": "P2"
  },
  {
    "name": "Irfan Sayed",
    "store": "Pali Hill, Bandra",
    "region": "West",
    "priority": "P2"
  },
  {
    "name": "kaviya Palanisamy",
    "store": "Express Avenue",
    "region": "South",
    "priority": "Aug AOV ok"
  },
  {
    "name": "Krish Ayar",
    "store": "Oberoi Sky City",
    "region": "West",
    "priority": "P2"
  },
  {
    "name": "Manish Sharma",
    "store": "Jaipur Store",
    "region": "North",
    "priority": "P2"
  },
  {
    "name": "manohar pilla",
    "store": "Kemps Corner",
    "region": "West",
    "priority": "Aug AOV ok"
  },
  {
    "name": "Mohammed Baba",
    "store": "Sarath City-Hyderabad",
    "region": "South",
    "priority": "P0"
  },
  {
    "name": "Mohd Sadath",
    "store": "LakeShore Mall",
    "region": "South",
    "priority": "Aug AOV ok"
  },
  {
    "name": "Mohiz Shaikh",
    "store": "Kemps Corner",
    "region": "West",
    "priority": "P1"
  },
  {
    "name": "Naga Sathish",
    "store": "Jubilee Hills",
    "region": "South",
    "priority": "P0"
  },
  {
    "name": "Neha Gaikar",
    "store": "Kalaghoda, Fort",
    "region": "West",
    "priority": "P1"
  },
  {
    "name": "Nibras Pathan",
    "store": "Kalaghoda, Fort",
    "region": "West",
    "priority": "P1"
  },
  {
    "name": "Niranjan N",
    "store": "Phoenix Marketcity, Whitefield",
    "region": "South",
    "priority": "P2"
  },
  {
    "name": "nitish sharma",
    "store": "DLF Midtown - Moti Nagar",
    "region": "North",
    "priority": "P1"
  },
  {
    "name": "omkar tambe",
    "store": "PMC Viman Nagar Pune",
    "region": "West",
    "priority": "P0"
  },
  {
    "name": "panku iglesias",
    "store": "Vegas Dwarka",
    "region": "North",
    "priority": "P0"
  },
  {
    "name": "Pradeep Pradeep",
    "store": "Ambience Vasant Kunj",
    "region": "North",
    "priority": "P0"
  },
  {
    "name": "Rahul Yadav",
    "store": "Andheri",
    "region": "West",
    "priority": "Aug AOV ok"
  },
  {
    "name": "rajesh nair",
    "store": "Inorbit Mall Malad West",
    "region": "West",
    "priority": "P0"
  },
  {
    "name": "Rajkumar Rajkumar",
    "store": "Indiranagar",
    "region": "South",
    "priority": "Aug AOV ok"
  },
  {
    "name": "ritika dubey",
    "store": "Juhu Store",
    "region": "West",
    "priority": "P0"
  },
  {
    "name": "S Nagasesha Reddy",
    "store": "Lavelle Road",
    "region": "South",
    "priority": "One off month"
  },
  {
    "name": "samir ansari",
    "store": "Andheri",
    "region": "West",
    "priority": "P0"
  },
  {
    "name": "Sarika Tyagi",
    "store": "South Ex.",
    "region": "North",
    "priority": "P2"
  },
  {
    "name": "Suchita Singh",
    "store": "Shakespearesarani",
    "region": "North",
    "priority": "P1"
  },
  {
    "name": "Sunil M",
    "store": "Lavelle Road",
    "region": "South",
    "priority": "One off month"
  },
  {
    "name": "suraj sarkar",
    "store": "LakeShore Mall",
    "region": "South",
    "priority": "P0"
  },
  {
    "name": "Thomas Vincent",
    "store": "Express Avenue",
    "region": "South",
    "priority": "P1"
  },
  {
    "name": "Yasin Sayyed",
    "store": "Kalaghoda, Fort",
    "region": "West",
    "priority": "Aug AOV ok"
  },
  {
    "name": "yogesh manawat",
    "store": "Jaipur Store",
    "region": "North",
    "priority": "P2"
  }
]
```

### Batch 2 roster — 14 stylists, August baseline (this batch started training in August, so it has no July data — the tables gracefully show "N/A" for July, this is expected, don't try to backfill it)

```json
[
  {
    "name": "Hiten zakhariya",
    "store": "Sindhu Bhavan Marg",
    "region": "West"
  },
  {
    "name": "Nisar Mall",
    "store": "Sindhu Bhavan Marg",
    "region": "West"
  },
  {
    "name": "Hari Krishn Sharma",
    "store": "Sindhu Bhavan Marg",
    "region": "West"
  },
  {
    "name": "Akshay Jadhav",
    "store": "Juhu Store",
    "region": "West"
  },
  {
    "name": "Sharik Shaikh",
    "store": "Juhu Store",
    "region": "West"
  },
  {
    "name": "Sushant More",
    "store": "Juhu Store",
    "region": "West"
  },
  {
    "name": "Trisha Roy",
    "store": "Koregaon Park",
    "region": "West"
  },
  {
    "name": "krishna kulkarni",
    "store": "PMC Viman Nagar Pune",
    "region": "West"
  },
  {
    "name": "omkar tambe",
    "store": "PMC Viman Nagar Pune",
    "region": "West"
  },
  {
    "name": "arif shaikhh",
    "store": "Kalaghoda, Fort",
    "region": "West"
  },
  {
    "name": "Neha Gaikar",
    "store": "Kalaghoda, Fort",
    "region": "West"
  },
  {
    "name": "Yasin Sayyed",
    "store": "Kalaghoda, Fort",
    "region": "West"
  },
  {
    "name": "adnan zeri",
    "store": "Pali Hill, Bandra",
    "region": "West"
  },
  {
    "name": "Irfan Sayed",
    "store": "Pali Hill, Bandra",
    "region": "West"
  }
]
```

Batch 2's period selector has every July-based option disabled, since there's no July baseline for this batch.

### Tracker's period selector

Six modes: `jul-aug`, `aug-sep`, `jul-sep`, `sep-oct`, `aug-oct`, `jul-oct` (the `jul-*` ones are Batch 1 only; Batch 2 defaults to `aug-oct`). Each stylist's RAW entry carries `jul`, `mtd` (= frozen August final, kept for backward compatibility), `weeks` (August week-by-week, Mon–Sun boundaries with partial weeks at month start/end), `aug` (same as `mtd`), `sep` (frozen September final) and `oct` (live October MTD — the one that keeps changing as new files arrive).

**SM Cohort tab of the tracker** (added 2026-10-06; open directly with `stylist-weekly-tracker.html#sm`). The 7 SM-cohort stores (same list as `SM_COHORT_STORES` in index.html), baseline always August. Data block `SM_COHORT_DATA` is written by `scripts/update_sm_cohort.py`, which `daily_refresh.py` runs after `update_tracker.py`; its state is `data/sm_cohort.json` (commit it with the HTML): one block per month from Aug-2026 (store and stylist, new / repeat / all revenue, bills, units) and one target block per month. **Once per month, load the targets:** `update_sm_cohort.py --html stylist-weekly-tracker.html --sales <mtd csv> --daywise-targets "Daywise <Month> target.xlsx" --store-targets "OND overall target.xlsx"` (sheet defaults to the month's short name). Revenue targets, store and stylist, come from the day-wise file; New / Repeat AOV and customer (bill) targets from the monthly sheet, whose revenue column is not used. Until a month's targets are loaded the tab still refreshes, without target columns. At a month transition also pass the closed month's full file via `--sales` so its last day is included. All maths (target to date, bill targets scaled to the day-wise revenue target, the four-way gap split = (bills − target bills) × target AOV and (AOV − target AOV) × bills, for new and repeat) is in the page's `sm*` functions. The daywise loader only reads the wide Oct-26 layout, so September shows without targets.

**Adding a month to the tracker** (done for October on 2026-10-05): run `update_tracker.py --period <mon>` with the new month's first file, then in the HTML add the `PERIOD_META` entries (`<prev>-<mon>`, `aug-<mon>`, `jul-<mon>`; the first two need a `b2Desc`), the period and "Did not grow" dropdown options plus `GROWTH_FILTERS`, a table column (`renderHeader`, `sortValue`, `renderTable`), `restKeyMap`, and a detail-panel row. Reword the month that just closed so it no longer says "MTD" / "Sep 1–30 only": `daily_refresh.py` bumps every `Data as of … — <Month> MTD`, `<Month> MTD (N days)` and `<Mon> 1–N only|MTD` string it finds, and needs at least 4 / 3 of the first two for the live month.

## 5a. Footfall and conversion (Overview, Region-wise, Store-wise; added 2026-10-20)

Each of the three tabs ends with a footfall and conversion table, comparing the last 7 days with the 7 days before, and month to date with the same dates last month. Both windows end on the last day of the selected range, or on the last footfall day if footfall is a day behind. Conversion = bills ÷ walk-ins and new-customer conversion = new-customer bills ÷ new walk-ins (HO's "NC conversion"). Both count only store-days whose footfall was logged. Above 100% is shown muted with a `*`: the store under-logged walk-ins (several high-street stores do). The data is `SEED_FOOTFALL` in index.html, written by `scripts/update_footfall_dashboard.py`, which `daily_refresh.py` runs right after `footfall.py fetch`. It holds walk-ins per store per day from the 1st of last month, plus last month's daily bills from `data/months/<prev>.json`; the live month's bills come from SEED_DAYS. So at a month transition, the archive snapshot must exist before the next daily run, or last-month conversion shows "—". The tables are hidden on archived-month views. The SM Cohort tab has the same table plus August (the SM baseline, full month) columns, from `SEED_FOOTFALL.baseline`. The tracker's SM view has a "Footfall & conversion" lens fed by `SM_FOOTFALL` (same script). It shows footfall per day and conversion vs August, plus last 7 days and MTD vs the same dates last month for the live month. Repeat-customer conversion is left out on purpose: HO's repeat walk-ins don't line up with Shopify's returning flag, so it often tops 100%. The Overview also has a "Conversion MTD" card in its top row.

## 6a. Category tab hierarchy (Category → Sub-category 1)

The Category tab groups sales by merchandising's own hierarchy, taken from the **Base** sheet of the
ENIGMA stock report (`sku_code` → `Category` → `Sub-Category 1`), matched to the sales file on
`Product variant SKU`. The map lives in `data/sku_category_map.csv`; rebuild it whenever a newer stock
report is shared (new SKUs otherwise land in "Other (not in Base file)"):

    python scripts/build_sku_category_map.py --stock "ENIGMA STOCK REPORT dd.mm.yyyy ....xlsb"   # needs pyxlsb

- `bsc_common.prepare_sales_df` adds `CatL1`/`CatL2`; each `SEED_DAYS` day carries a `catTree`
  (`{Category: {Sub-category 1: [revenue, units]}}`) next to the old flat `categories`.
- Made-to-measure shirts are not stock items, so they are not in Base. `categorize()` marks a shirt as MTM
  when its SKU has no dash (`BOMSH...`) or starts `BOM-SHI-CU-` (custom shirts from RTW-range fabrics --
  confirmed MTM by Vaibhav 2026-10-07; counted as RTW before that). They show under MTM Shirts as two
  sub-rows by SKU family. Shipping, gift cards and no-product-type lines stay as their own rows.
- Months archived before 2026-10-07 (`data/months/`, Sep 2026 and earlier) still carry the old split
  with BOM-SHI-CU inside "RTW Shirt".
- Last-month comparison uses `BASELINE.prevMonthCatTree` / `prevMonthDailyCatTreeUnits`, rebuilt by
  `--new-month --prev-month-sales` like the other prevMonth* keys.
- Archived months saved before 2026-10-07 have no `catTree` and still show the flat category list.

**Region filter (added 2026-10-14).** A dropdown on the Category tab picks All (stores + online), All stores, North, South, West or Online. It reads each day's `catTreeRegion` (built by `build_seed_days` via `build_cat_tree_by_region`; every non-store location counts as Online) and the `BASELINE` keys `prevMonthCatTreeRegion` / `prevMonthDailyCatTreeUnitsRegion` (built by `build_prev_month_baselines`, inserted automatically on `--new-month`). Shares are of the selected scope, this month and last. Before this, the tab's single view compared this month's stores + online against last month's stores-only baseline (`prevMonthCatTree` is offline-only), which overstated online-heavy categories' change in share. The "All (stores + online)" option fixes that by using online on both sides. Archived months have no per-region data, so they keep the old single view and show no dropdown.

## 6b. Forecast page (`forecast-1ad8b79c.html`, `scripts/forecast.py`, `data/`)

Offline-store revenue forecast: current-month landing vs target, next 7 days, next month, per region/store, "why this forecast" explanations, plus an accuracy section. Added 2026-09-25 as a tab in index.html, then **moved the same day to its own unlinked page `forecast-1ad8b79c.html`** at the user's request — the main dashboard link is widely shared and they don't want those viewers to see the forecast. Never link to it from index.html or other pages. It is *unlisted, not private*: the repo and GitHub Pages site are public, so anyone browsing the repo can find it. Its month/daily/store targets are copied in by `forecast.py` from index.html's `TARGETS`/`DAILY_TARGETS` (`--dashboard index.html`), using the same exact-daily-else-weekday/weekend rule as `storeTargetForDay()`, and only when those targets are for the current month.

- **Files:** `data/sales_history_daily.csv` (date × POS location revenue/bills/units since 2024-01-01, all locations incl. Online), `data/forecast_log.csv` (every network-level forecast ever made, 1–62 days ahead, `source` = `backtest` or `live`), `data/forecast_backtest.json` (walk-forward results + the champion blend policy), `data/forecast_config.json` (closed stores with their region, temporarily closed stores, festival calendar — **extend the festival dates every year and have HO check them**; 2027 dates are provisional).
- **Daily:** `daily_refresh.py` runs `forecast.py run --sales <MTD csv> --html forecast-1ad8b79c.html --dashboard index.html` as its last step (~30 s). It merges the MTD file into the history (idempotent — replaces those dates), retrains on everything, forecasts, appends to the log and rewrites `const FORECAST` in the forecast page. Non-fatal: on failure `data/` and the forecast page are restored and it keeps the previous day's numbers. **Commit `data/` and `forecast-1ad8b79c.html` together with the HTML files.**
- **Month transition (manual):** the daily task skips the 1st/2nd, so the last day of the closed month never reaches the history through it. Run `forecast.py run --sales "<complete previous month csv>" --sales "<new MTD csv>" --html forecast-1ad8b79c.html --dashboard index.html` after the `--new-month` dashboard update (and after new month targets are loaded, so the page picks them up). If you forget, the next run stops with a "gap" message rather than training on a hole.
- **Method:** three per-store forecasters summed to region/network — A (last 4 same weekdays), B (A × network's same-weeks-last-year movement), G (HistGradientBoosting on target/level ratio). Blended with weights re-learned each run from the last 120 days of scored forecasts (policy `adaptive`); an optional bias-correction policy lost the backtest and is off. 80% ranges = logged error quantiles for the same horizon window.
- **Month landing (added 2026-09-26, revised same day):** landing = MTD actual + a rest-of-month forecast chosen **per phase of the month** by `score_landing()`/`choose_landing()`: days 1-7 `latest`, days 8-21 `avg_start_latest_noB` (average of the forecast made just before the month began and the newest forecast's methods A+G), days 22+ `latest`. Why: the newest forecast over-reacts to a strong/weak start (days 8-14 miss 4.63% -> 3.87% with the blend), but late in the month a start-of-month forecast that has already proven wrong only drags the landing — the first version blended on every day and put Sep-2026 at Rs10.25Cr on day 25 when the 31-Aug forecast had been 14% high all month (per-phase fix: Rs10.15Cr, main dashboard's flat run-rate said Rs10.05Cr). Each run re-scores all candidates per phase on the last 365 days of the log and switches a phase only if another method is >= 5% (relative) better over >= 20 origins. Regions/stores are scaled by the same factor so they add up. The daily chart/next-7-days still use the plain daily forecast. Note the overall differences between these landing methods are small (a few hundredths of a point on average) — the per-phase rule matters most on the individual days where the start-of-month forecast is badly off.
- **Festival-aligned last year (added 2026-10-18):** B's last-year factor (and the same feature in G) used to compare each day with 364 days earlier. Diwali moves (1 Nov 2024, 20 Oct 2025, 8 Nov 2026), so the live forecast on 18-Oct-2026 had no pre-Diwali lift at all and treated 8 Nov like any other Sunday. `ly_index()` now maps each day inside a moving festival's window (`MOVING_FESTIVALS`: diwali, dussehra, holi, eid, rakhi, ganesh, in that priority where windows overlap; window from `festival_windows`, default -10..+5) to the same offset from last year's occurrence, for both the target day and the origin's 28-day baseline. Everything else stays 364 days back. In both past seasons the bump peaks 3 to 1 weeks before Diwali (~1.3-1.4x the pre-season level, roughly Navratri/Dussehra), the Diwali week itself dips, and November/December stay high (weddings, not in the calendar). Backtest (18 months, rerun on data through 17-Oct-2026, old vs new on the same data): next day 14.1% -> 14.0%, next 7 days 7.5% -> 7.3%, landing@14 4.1% -> 3.6% (better in both halves), festive-month week 7.3% -> 6.9% and landing@14 4.1% -> 3.2%; **full-month-ahead got worse, 6.1% -> 6.4%**, almost all of it Oct-2025 (-8.7% -> -14.0%), the only Diwali month in the test. It was shipped on the combined backtest score; the champion policy became `equal`. Re-check month-ahead once Oct/Nov 2026 close. Set `FEST_ALIGN = False` to switch it off (then rerun the backtest).
- **Changing the model:** edit `forecast.py`, then `forecast.py backtest --months 18` (~8 min) — it re-scores all policies, reseeds the backtest rows in the log and picks the champion. Only ship a change if its backtest numbers beat the previous `forecast_backtest.json`.
- **Stores:** closures are detected from a ≥14-day zero-sales gap (e.g. R.K. Salai's renovation) and the store rejoins automatically when it sells again, seeded from its pre-closure level. Stores with <28 days of history use a run-rate fallback. Stores that haven't opened aren't forecast. A store permanently closing needs adding to `closed_stores` only if it's also removed from `REGION_MAP`.
- **"Why this forecast" section:** `compute_insights()` in `forecast.py` derives every explanation on the page from the history on each run — the month-to-month bridge (month length, weekend-count calendar effect, learned season/festival/trend), same-store next÷this-month ratios for past years (weekend-adjusted) vs what the forecast assumes, per-region festival-window lift, 13-week same-store YoY growth, weekend multipliers, the three methods' separate totals, and store movers vs the same 4 weeks last year. The JS only turns these numbers into sentences — don't hard-code claims there; add a computed field instead. The collapsible "The science behind it" text is static except the backtest numbers — update it if the method changes.
- **Footfall (added 2026-09-27) -- collected, NOT used by the model yet.** `scripts/footfall.py` turns HO's "FF Master File" (Google Sheet `1IGzh7GR2GmsJqPAVu6sCHLshi9CG43sxP57CZKpBE20`, one "<Month> 26 FF" tab per month) into `data/footfall_history_daily.csv` (date, store, new, repeat, total; POS store names), from Oct 2025. `daily_refresh.py` runs `footfall.py fetch` (downloads the sheet as xlsx) every day, non-fatal; `footfall.py import --xlsx <file>` handles a file the user uploads. Parsing is by position, not labels: first date block = New, second = Repeat, lined up row-by-row with the New block's dates (the August 2026 tab's Repeat block carries July's dates). New + Repeat is authoritative; the sheet's own TOTAL block has formula errors in some months (Oct-Dec 2025, June 2026) and is only used as a reported cross-check. Store-days >10x the store's median are blanked as typos and printed (Kemps Corner 23-Sep-2026 = 1000/105030, Kurla 26-Oct-2025 repeat 148). Old 2025 tab spellings are mapped in `ALIASES` (each checked against sales bills: footfall-bills correlation 0.6-0.9, conversion ~55-64%/month). **Walk-forward test (`scripts/ff_experiment.py`, Jan-Sep 2026): adding footfall trend/new-share features to G made day/week/month-ahead slightly worse and only landing@14 marginally better, inconsistent between halves -> not shipped.** Re-run it once footfall covers a full year incl. a festive season (~Jan 2027); ship only if it wins on both halves.
- **Known limits (2026-09):** only two prior festive seasons, so Oct–Dec month-ahead forecasts are the weakest (backtest Dec 2025 missed by 13%); store-level single days miss by ~50% (use store rows for direction only). West's Oct/Sep same-store uplift is ~1.5× in both past years (Navratri/Dussehra) — a big West October forecast is expected, not a bug.

## 6c. Store briefing page (`store-briefing.html`, `scripts/update_store_briefing.py`)

One page per store for the morning huddle, printed as one sheet: store bars (Sales: Target, New/Repeat bills, UPT, New conv.; Ops: NPS, Compliance, Fit) with each one's action beside it, then the stylist grid. (Page 3, HO's General Briefing, was removed on 2026-11-30; page 2, New / Repeat / Stylist-wise, and the per-store "High refunds & CNs: control this first" call-out were removed on 2026-12-11, both at the user's request. `BRIEFING_CONTENT`, `renderHOContent()`, `returnsAlert()`, `newCustomerSection()`, `repeatCustomerSection()` and `stylistSection()` are still in the file but not shown. The store list's refunds & CN watch table is still shown.) `daily_refresh.py` regenerates its `BRIEFING_DATA` every day (step 8, after the footfall fetch), so commit `store-briefing.html` with the other files. `BRIEFING_CONTENT` (HO's talking-points PDF) is still transcribed by hand and carries its own date on the page.

- **LTR row (added 2026-12-11, user request):** LTR = distinct repeat customers this month x days in month / days elapsed, divided by the store's lifetime customer base at the start of the month (Store Pulse method, same as `elevate_tracker.py`). Target = the month's Rpt Cust target / the same base. Base: `data/ltr_base.json` (`base_start` 2026-12 from the Store Pulse page's Sep-26 anchor + its Sep-Nov new-customer counts; matches Elevate's Nov bases). Every run writes this month's distinct new customers per store to its `new`, and the next month's base rolls forward from them, so the file must be committed with the page. PMC Viman Nagar has no base (not in Store Pulse): its LTR row shows "No data yet". When behind, the action is "Bring back N more past customers this month" (N = Rpt Cust target minus repeat customers so far).
- **New conv. action** reads "N new bills" (user, 2026-12-11; it was "Bill N of the ~M new walk-ins").
- **Page 1 since 2026-11-30** (user request; layout = option C "Grid" of the Nov 19 options page): `d.plan`, written by `build_plan()`, rendered by `planToday()` + `planGrid()` (the older hero / `todaySection()` / scores blocks below only show if a store has no `plan`). "Today · what to do" = today's store target, repeat and new bills to go (the month's Rpt Cust / New Cust bill targets; repeat bills are how LTR moves, so the page counts them rather than showing LTR as a %), then numbered actions: calls (repeat bills needed today x `CALLS_PER_REPEAT_BILL` = 11, from the Oct store calling report's 8.8% conversion), new walk-ins to bill (when conversion is below target), +1 piece on every Nth new bill (when new UPT is below last month), NPS call-backs (passives + detractors this month), each compliance parameter scored below max in its latest week (`COMPLIANCE_ACTIONS` wording), and untagged-stylist notes. The grid has the store row and one row per stylist with a revenue target: target % to date, new / repeat bills done vs target (the store's bill targets split by the stylist's share of the store's revenue target, a proposal not yet confirmed by HO), UPT (stylist vs store; store vs last month), NPS and fit per stylist (from `data/shopify_orders/nps_raw.json` and the fit campaign's order IDs in `order_details.csv.gz`; git-ignored, so a worktree run needs `--orders-dir <main repo>/data/shopify_orders` or those cells stay blank), and each stylist's own list for today. A day's bill ask is capped at twice the store's / stylist's daily average so far (`MAX_DAY_STRETCH`), because near month end the whole gap over one day is not a plan. Colours: bills vs the target for days elapsed (≥100% green, ≥90% amber); NPS / fit / compliance green ≥70, amber ≥50.
- **"What to do today"** (`d.today`, written by the script, rendered by `todaySection()`): today's store target, yesterday vs its target, the pace line, then up to three focus items and the stylist notes. Focus items come from four store-team levers only: new-customer conversion, New AOV, repeat customers, Repeat AOV. A lever is listed only when it is behind target, and they are ranked by the revenue the gap has cost month to date. New-customer footfall is deliberately not a lever: a store cannot act on it today.
- **Stylist notes** use each stylist's own day-wise target (available since Oct-26): who is under 80% of target to date, who is ahead, who has a target but no bills in their name, and untagged sales above 8% of the store. Target-file names are matched to sales-file names case-insensitively, then by close spelling or a shorter form of the same name.
- **Targets** are loaded once a month and cached in `data/briefing_targets.json`:
  `python scripts/update_store_briefing.py --html store-briefing.html --sales <mtd csv> --daywise-targets "Daywise <Month> target.xlsx" --store-targets "OND overall target.xlsx"`.
  Month revenue target = the day-wise Store Total row; New/Repeat revenue = that total split by the monthly sheet's `New Rev %`; bill targets = `New Cust` / `Rpt Cust`; conversion target = `NC Conversion`. With no targets for the month the step fails (non-fatal) and the page keeps the previous day.
- A store with targets but no sales in the month (R.K. Salai in Oct-26) gets no briefing.
- **High refunds & CNs** (added 2026-10-21, `d.returns` + `BRIEFING_DATA.returnsWatch`): store refunds and credit notes come from index.html's `SEED_REFUNDS` / `SEED_CN` (Viman Nagar/KEMPS CORNER folded as on the Refunds & CN tab). Each is taken as a % of the store's own revenue over the days its own file covers (`through` for refunds, `cnThrough` for credit notes: the latest processed date, set by `process_refund_sheet` and `load_refund_ledger.py`). Since 2026-12-24 the two are rated separately, because the files can end weeks apart; before that, the earlier date was used for both, which overstated whichever file ran longer. A store is called out (user rule, 2026-10-23) when its refunds are above 0.6% of its revenue (`REFUND_LIMIT`) or its credit notes are above the all-store credit-note rate, with no minimum amount. (Until 2026-10-23 it was refund + CN at 1.25x the all-store rate and at least ₹50,000.) It then gets a red "control this first" box at the top of page 1, with the actions for whichever of the two is over its line. The store-select list shows each store's refund and CN amount and %, with the one that is over in red. The same call-out is the first point of its page 3 (General Briefing), above the HO talking points. It is also listed, worst first, on the store-select page. In print, page 1 zooms to 0.93 when the box is shown so it stays on one sheet. Without the month in `SEED_REFUNDS`/`SEED_CN` there are no call-outs. Refund data older than this change has no `through`, so it is rated against month-to-date revenue. **Per-store reasons** (added 2026-10-21): `process_refund_sheet` and `load_refund_ledger.py` also write `byStoreReason` ({store: {reason code: ₹}}) and `byStoreTop` (each store's 3 largest orders as [order, ₹, reason]) into each month of `SEED_REFUNDS`/`SEED_CN`. The briefing adds refunds and CN together by reason and shows a "Why:" line in the box and on page 3, with the store's main reason, its % of revenue against the all-store rate and the next reasons of 10% or more. When one order is 50% or more of the store's total (`ONE_OFF_SHARE`), it names the order, gives the rate without it, and the first action becomes "check this order with HO". Otherwise a main reason of 30% or more (`MAIN_REASON_SHARE`) adds a reason-specific first action (`REASON_ACTIONS`). Below 30% the line says no single reason stands out. The store-select list shows the main reason. Months loaded before this change have no per-store reasons, so the line is left out; to add it, reload the month with the same loader.
- **Scores** (NPS, audit) are the sales month's figures from the store audit report card's data (`data/store_audit_nps.json`, `data/store_audit_data.js`, section on `store-audit.html`), computed the same way: NPS = promoters minus detractors over responses, audit = the compliance Avg over the month's weeks. Refresh those two files and the next briefing run picks them up. A store with no survey responses in the month shows no NPS. `--compliance <xlsx>` still overrides the audit score; if the report card has nothing for the month, the audit score is carried forward from the previous `BRIEFING_DATA`. The page lays the briefing out as three pages (Synopsis; New, Repeat & Stylist-wise; General Briefing), one A4 sheet each in print. The old `generate_briefing_data.py` (Sep-26 target layout) is kept only for its shared helpers.
- **Cross-check against the Store Pulse page** (https://claude.ai/artifact/L31BcALVyUPftieBnJ1BBE, built by someone else from the same exports): read it with the Artifact tool, then `python scripts/crosscheck_store_pulse.py --artifact <saved html>`. It compares revenue, bills and targets per store through the latest day both sides have, and lists every store that disagrees. The page is a snapshot and is often a day behind.

## 7. Verification discipline — do this before every push

1. **Syntax-check** both files after any edit:
   ```bash
   python3 -c "
   import re
   with open('index.html', encoding='utf-8') as f: content = f.read()
   js = re.findall(r'<script>(.*?)</script>', content, re.DOTALL)[-1]
   with open('/tmp/check.js','w', encoding='utf-8') as f: f.write(js)
   "
   node --check /tmp/check.js && echo OK
   ```
2. **Cross-verify pooled AOV matches** between the main dashboard's Training Cohort tab and the tracker, using the real embedded data (not just eyeballing) — this has caught real bugs multiple times (missed store overrides, stale REST_POOLED figures, partial-day data).
3. Watch for **partial/incomplete "latest day"** data — several times a sales file's most recent day showed a suspiciously low total (an early-morning export before the day's sales came in). Flag this to the user rather than silently treating it as a real low day; a later file with the same date range usually corrects it.

## 8. Style/format conventions established in chat

- ₹ formatted as `₹XX,XXX` (Indian digit grouping) or `₹XX.XXL` / `₹X.XXCr` for large numbers in prose.
- When asked for a shareable image/PDF/report, check `/mnt/skills/public/` for the relevant skill (pdf, docx, pptx) before building.
- Positive framing for anything shared with stakeholders (e.g. "Growth Opportunity List" rather than "Stylists Not Improving").
- The user (Vaibhav) prefers being told directly when a number looks off or a request has a data-quality caveat, rather than being given a clean-looking number that turns out to be wrong later — several past corrections in this project came from him pushing back on a number that "looked too good," and that pushback was right every time it happened. Don't round that instinct off the answer.
