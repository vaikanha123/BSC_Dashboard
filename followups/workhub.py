"""WorkHub page: one screen with everything Vaibhav needs in the morning.

Built from data that already refreshes on its own:
  - sales MTD vs target ........ repo index.html (SEED_DAYS, DAILY_TARGETS, REGION_MAP), pushed daily at 10 AM
  - NPS / fit by store ......... repo data/store_audit_nps.json, store_audit_fit.json (10:45 task)
  - Project Elevate ............ repo data/elevate_history.json + elevate_targets.json (11:55 task)
  - follow-ups ................. WorkHub state.json (hourly collector + 15-min timer check)
  - calendar, automations, note  feed.json written by the hourly collector (Claude task)
Called by followups.py every time the follow-up state is saved, so the page is never more than an hour old.
The page is private (email subjects, Slack asks) and lives only in %LOCALAPPDATA%\\BSCFollowups.
"""
import calendar
import datetime as dt
import html
import json
import os
import sys

DEFAULT_REPO = r"C:\Users\omkar\Desktop\Claude Runbook\repo"


def esc(s):
    return html.escape(str(s if s is not None else ""), quote=True)


def inr(v):
    """Indian short money: ₹4.10 Cr, ₹26.3 L, ₹85K."""
    if v is None:
        return "–"
    a = abs(v)
    if a >= 1e7:
        s = f"₹{v / 1e7:.2f} Cr"
    elif a >= 1e5:
        s = f"₹{v / 1e5:.1f} L"
    elif a >= 1e3:
        s = f"₹{v / 1e3:.0f}K"
    else:
        s = f"₹{v:.0f}"
    return s


def pct(n, d):
    return None if not n or not d else n / d * 100


def nps_score(c):
    n = sum(c) if c else 0
    return round((c[0] - c[2]) / n * 100, 1) if n else None


# ---------------------------------------------------------------- data
def load_sales(repo):
    sys.path.insert(0, os.path.join(repo, "scripts"))
    try:
        from bsc_common import extract_const
    except Exception:
        return None
    try:
        content = open(os.path.join(repo, "index.html"), encoding="utf-8").read()
        region_map = extract_const(content, "REGION_MAP")
        seed = extract_const(content, "SEED_DAYS")
        targets = extract_const(content, "DAILY_TARGETS")
        try:
            targets = dict(targets, Online=extract_const(content, "ONLINE_DAILY_TARGETS"))
        except Exception:
            pass
    except Exception:
        return None
    dates = sorted(seed)
    if not dates:
        return None
    last = dt.date.fromisoformat(dates[-1])
    mk = last.strftime("%Y-%m")
    dim = calendar.monthrange(last.year, last.month)[1]
    stores = {}
    names = set(region_map) | {s for d in dates for s in seed[d]["stores"]}
    for s in names:
        mtd = sum(seed[d]["stores"].get(s, 0) for d in dates)
        bills = sum(seed[d].get("bills", {}).get(s, 0) for d in dates)
        units = sum(seed[d].get("storeUnits", {}).get(s, 0) for d in dates)
        t = targets.get(s, {})
        month_t = sum(v for k, v in t.items() if k.startswith(mk))
        mtd_t = sum(v for k, v in t.items() if k.startswith(mk) and k <= dates[-1])
        yday = seed[dates[-1]]["stores"].get(s, 0)
        yday_t = t.get(dates[-1])
        stores[s] = {"store": s, "region": region_map.get(s, "Online" if s == "Online" else "Other"),
                     "mtd": mtd, "mtdT": mtd_t or None, "monthT": month_t or None,
                     "proj": mtd * dim / last.day, "bills": bills, "units": units,
                     "yday": yday, "ydayT": yday_t}
    return {"last": last, "days": dim, "stores": stores}


def load_json(repo, name):
    try:
        with open(os.path.join(repo, "data", name), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None


def load_health(repo):
    out = {}
    for key, fname in (("nps", "store_audit_nps.json"), ("fit", "store_audit_fit.json")):
        d = load_json(repo, fname)
        if not d or not d.get("months"):
            continue
        months = d["months"]
        cur, prev = months[-1], (months[-2] if len(months) > 1 else None)

        def network(mkey):
            tot = [0, 0, 0]
            for s in d["stores"].values():
                c = s.get(mkey)
                if c:
                    tot = [a + b for a, b in zip(tot, c)]
            return nps_score(tot), sum(tot)

        per_store = []
        for s, m in d["stores"].items():
            c = m.get(cur["key"])
            if c and sum(c) >= 5:
                per_store.append((nps_score(c), s, sum(c)))
        per_store.sort()
        out[key] = {"cur": cur, "prev": prev, "net": network(cur["key"]),
                    "netPrev": network(prev["key"]) if prev else (None, 0), "worst": per_store[:3]}
    return out


def load_elevate(repo):
    hist, tg = load_json(repo, "elevate_history.json"), load_json(repo, "elevate_targets.json")
    if not hist or not tg:
        return None
    day = sorted(hist)[-1]
    start, end = (dt.date.fromisoformat(x) for x in tg["window"])
    target = {(r["cohort"], r["store"]): r.get("dec") for r in tg["rows"]}
    cohorts = {}
    for r in hist[day]:
        c = cohorts.setdefault(r["cohort"], {"on": 0, "n": 0, "nodata": 0})
        t = target.get((r["cohort"], r["store"]))
        if r.get("value") is None or t is None:
            c["nodata"] += 1
            continue
        c["n"] += 1
        if r["value"] >= t:
            c["on"] += 1
    d = dt.date.fromisoformat(day)
    return {"day": d, "dayNo": (d - start).days + 1, "len": (end - start).days + 1, "cohorts": cohorts}


def load_feed(data_dir):
    try:
        with open(os.path.join(data_dir, "feed.json"), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


# ---------------------------------------------------------------- summary
def build_summary(sales, follow, health, elevate):
    out = []
    if sales:
        offline = [r for r in sales["stores"].values() if r["region"] in ("North", "South", "West")]
        tg = [r for r in sales["stores"].values() if r["mtdT"]]
        mtd = sum(r["mtd"] for r in tg)
        mtd_t = sum(r["mtdT"] for r in tg)
        a = pct(mtd, mtd_t)
        if a is not None:
            out.append(f"Sales are at <b>{a:.0f}%</b> of target month-to-date ({inr(mtd)} vs {inr(mtd_t)}), "
                       f"day {sales['last'].day} of {sales['days']}.")
        behind = sorted((r for r in offline if r["mtdT"]), key=lambda r: r["mtd"] / r["mtdT"])
        if behind:
            names = ", ".join(f"{esc(r['store'])} ({r['mtd'] / r['mtdT'] * 100:.0f}%)" for r in behind[:3])
            out.append(f"Furthest behind: {names}.")
    if follow["overdue"]:
        kinds = []
        for src, one, many in (("approval_group", "approval batch", "approval batches"),
                               ("slack", "Slack ask", "Slack asks"),
                               ("gmail_inbound", "email to answer", "emails to answer"),
                               ("gmail_sent", "email waiting on others", "emails waiting on others"),
                               ("escalations", "escalation alert", "escalation alerts"),
                               ("manual", "reminder", "reminders")):
            n = sum(1 for i in follow["overdue"] if i["source"] == src)
            if n:
                kinds.append(f"{n} {one if n == 1 else many}")
        out.append(f"<b>{len(follow['overdue'])} follow-ups overdue</b>: " + ", ".join(kinds) + ".")
    else:
        out.append("No follow-ups overdue.")
    n = health.get("nps")
    if n and n["net"][0] is not None:
        prev = n["netPrev"][0]
        trend = "" if prev is None else (f", up from {prev:.0f}" if n["net"][0] > prev else f", down from {prev:.0f}")
        out.append(f"NPS {n['cur']['label']} is <b>{n['net'][0]:.0f}</b>{trend} ({n['net'][1]} replies).")
    if elevate:
        parts = [f"{c} {v['on']}/{v['n']}" for c, v in elevate["cohorts"].items() if v["n"]]
        if parts:
            out.append(f"Project Elevate day {elevate['dayNo']} of {elevate['len']}: stores at Dec target — "
                       + ", ".join(parts) + ".")
    return out


# ---------------------------------------------------------------- render
CSS = """
:root{--bg:#f6f5f2;--card:#fff;--ink:#1d1d1b;--muted:#6b6a66;--line:#e4e2dc;--good:#1f7a4d;--warn:#b26b00;--bad:#b3261e;
--accent:#2f5d8a;--chip:#efeee9;--tick:#1d1d1b;--tickfg:#f6f5f2}
@media (prefers-color-scheme:dark){:root{--bg:#141413;--card:#1d1d1b;--ink:#ecebe7;--muted:#9c9a94;--line:#2e2d2a;
--good:#5cc08b;--warn:#e0a33a;--bad:#ef7468;--accent:#7fb0e0;--chip:#2a2926;--tick:#000;--tickfg:#ecebe7}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 system-ui,-apple-system,"Segoe UI",sans-serif}
a{color:var(--accent);text-decoration:none}a:hover{text-decoration:underline}
.ticker{background:var(--tick);color:var(--tickfg);overflow:hidden;white-space:nowrap;font:12px/28px ui-monospace,Consolas,monospace}
.ticker .run{display:inline-block;animation:tick 120s linear infinite}
.ticker span{margin-right:28px}.up{color:#5cc08b}.dn{color:#ef7468}
@keyframes tick{to{transform:translateX(-50%)}}
header{display:flex;justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:8px;padding:18px 16px 6px;max-width:1280px;margin:0 auto}
header h1{margin:0;font-size:22px;letter-spacing:-.01em}header .meta{color:var(--muted);font-size:12px}
main{max-width:1280px;margin:0 auto;padding:8px 16px 32px;display:grid;gap:14px;grid-template-columns:repeat(12,1fr)}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px;min-width:0}
.card h2{margin:0 0 10px;font-size:12px;font-weight:600;letter-spacing:.06em;text-transform:uppercase;color:var(--muted);display:flex;justify-content:space-between;gap:8px}
.s12{grid-column:span 12}.s8{grid-column:span 8}.s6{grid-column:span 6}.s4{grid-column:span 4}
@media (max-width:900px){.s8,.s6,.s4{grid-column:span 12}}
.brief li{margin:4px 0}.brief ul{margin:0;padding-left:18px}
.big{font-size:30px;font-weight:650;letter-spacing:-.02em}.sub{color:var(--muted);font-size:12px}
.kpis{display:flex;gap:24px;flex-wrap:wrap;margin-bottom:10px}
table{width:100%;border-collapse:collapse;font-size:13px}td,th{padding:5px 6px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
th{font-weight:600;color:var(--muted);font-size:11px;text-transform:uppercase;letter-spacing:.04em}
td.n,th.n{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.bar{height:6px;background:var(--chip);border-radius:3px;overflow:hidden;margin-top:3px}.bar i{display:block;height:100%}
.good{color:var(--good)}.warn{color:var(--warn)}.bad{color:var(--bad)}
.bg-good{background:var(--good)}.bg-warn{background:var(--warn)}.bg-bad{background:var(--bad)}
.pill{display:inline-block;font-size:11px;padding:1px 7px;border-radius:10px;background:var(--chip);color:var(--muted);white-space:nowrap}
.item{padding:7px 0;border-bottom:1px solid var(--line)}.item:last-child{border:0}
.item .t{font-weight:550}.item .w{color:var(--muted);font-size:12px}
.empty{color:var(--muted);font-style:italic}
.dot{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:6px}
.ctx{font-size:12.5px;margin-top:3px;color:var(--ink)}
.item.click{cursor:pointer;border-radius:6px;padding-left:6px;padding-right:6px;margin:0 -6px}.item.click:hover{background:var(--chip)}
.item .ext{margin-left:4px;font-size:12px}
.panel{cursor:default;margin:8px 0 4px;padding:10px 12px;border:1px solid var(--line);border-radius:8px;background:var(--bg)}
.panel .msg{border-left:3px solid var(--line);padding:2px 0 2px 8px;margin:6px 0;font-size:12.5px;white-space:pre-wrap}
.panel .msg b{font-weight:600}.panel .msg .when{color:var(--muted);font-size:11px;margin-left:6px}
.panel .btns{display:flex;gap:8px;flex-wrap:wrap;margin-top:8px}
.panel button{font:inherit;font-size:13px;padding:5px 12px;border-radius:6px;border:1px solid var(--line);background:var(--card);color:var(--ink);cursor:pointer}
.panel button.primary{background:var(--accent);border-color:var(--accent);color:#fff}
.panel button:disabled{opacity:.5;cursor:default}
.panel textarea{width:100%;min-height:90px;margin-top:8px;font:inherit;font-size:13px;padding:8px;border-radius:6px;border:1px solid var(--line);background:var(--card);color:var(--ink)}
.panel .to{font-size:12px;color:var(--muted);margin-top:6px}.panel .status{font-size:12px;margin-top:6px}
.setup-banner{background:var(--chip);border-radius:8px;padding:8px 12px;font-size:13px}
"""


APP_JS = r"""
async function api(path, body) {
  const r = await fetch(path, {method: body ? 'POST' : 'GET',
    headers: {'X-WorkHub-Token': WH_TOKEN, 'Content-Type': 'application/json'},
    body: body ? JSON.stringify(body) : undefined});
  let j = {}; try { j = await r.json(); } catch (e) {}
  if (!r.ok) throw new Error(j.error || ('HTTP ' + r.status));
  return j;
}
function el(tag, cls, text) { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; }
function btn(label, cls, fn) { const b = el('button', cls, label); b.addEventListener('click', ev => { ev.stopPropagation(); fn(b); }); return b; }
function gone(item, msg) {
  item.style.opacity = .45; item.querySelector('.panel').hidden = true;
  const w = item.querySelector('.w'); if (w) w.textContent = msg;
  setTimeout(() => item.remove(), 1500);
}
function fill(item, d) {
  const p = item.querySelector('.panel'); p.innerHTML = '';
  if (d.context) p.appendChild(el('div', 'ctx', d.context));
  (d.messages || []).forEach(m => {
    const box = el('div', 'msg'); const h = el('div'); h.appendChild(el('b', '', m.from)); h.appendChild(el('span', 'when', m.when));
    box.appendChild(h); box.appendChild(el('div', '', m.text)); p.appendChild(box);
  });
  if (d.note) p.appendChild(el('div', 'to', d.note));
  const status = el('div', 'status');
  const row = el('div', 'btns');
  if (d.link) row.appendChild(btn(d.source === 'slack' ? 'Open in Slack' : 'Open in Gmail', '', () => window.open(d.link, '_blank')));
  row.appendChild(btn('Done', '', async b => { b.disabled = true; try { await api('/api/done', {id: d.id}); gone(item, 'Marked done'); } catch (e) { status.textContent = e.message; b.disabled = false; } }));
  row.appendChild(btn('Snooze ' + d.snooze_hours + ' hrs', '', async b => { b.disabled = true; try { await api('/api/snooze', {id: d.id}); gone(item, 'Snoozed'); } catch (e) { status.textContent = e.message; b.disabled = false; } }));
  p.appendChild(row);
  if (d.can_reply) {
    const ta = el('textarea'); ta.placeholder = d.reply_hint || 'Write your reply…'; p.appendChild(ta);
    let allBox = null;
    if (d.source !== 'slack') {
      const lab = el('label', 'to'); allBox = el('input'); allBox.type = 'checkbox'; allBox.checked = true;
      lab.appendChild(allBox); lab.appendChild(document.createTextNode(' Reply all'));
      p.appendChild(lab);
    }
    const to = el('div', 'to', d.reply_to ? ('To: ' + d.reply_to) : ''); p.appendChild(to);
    const send = btn('Send', 'primary', async b => {
      const text = ta.value.trim(); if (!text) { status.textContent = 'Type a reply first.'; return; }
      if (!confirm('Send this reply now?\n\n' + (d.reply_to ? 'To: ' + d.reply_to + '\n\n' : '') + text)) return;
      b.disabled = true; status.textContent = 'Sending…';
      try { const r = await api('/api/reply', {id: d.id, text: text, reply_all: allBox ? allBox.checked : false}); gone(item, r.message || 'Sent'); }
      catch (e) { status.textContent = 'Not sent: ' + e.message; b.disabled = false; }
    });
    const r2 = el('div', 'btns'); r2.appendChild(send); p.appendChild(r2);
  } else if (d.reply_blocked) {
    p.appendChild(el('div', 'to', d.reply_blocked));
  }
  p.appendChild(status);
}
document.querySelectorAll('.item.click').forEach(item => item.addEventListener('click', async ev => {
  if (ev.target.closest('a,button,textarea,input,label,.panel')) return;
  const p = item.querySelector('.panel');
  if (!p.hidden) { p.hidden = true; return; }
  p.hidden = false; p.textContent = 'Loading…';
  try { fill(item, await api('/api/item/' + item.dataset.id)); } catch (e) { p.textContent = 'Could not load: ' + e.message; }
}));
"""


def status_cls(a):
    if a is None:
        return ""
    return "good" if a >= 100 else "warn" if a >= 85 else "bad"


def bar(a):
    if a is None:
        return ""
    w = max(2, min(100, a))
    return f'<div class="bar"><i class="bg-{status_cls(a)}" style="width:{w:.0f}%"></i></div>'


def render(state, data_dir, repo, token=None):
    t_now = dt.datetime.now().replace(microsecond=0)
    sales = load_sales(repo)
    health = load_health(repo)
    elevate = load_elevate(repo)
    feed = load_feed(data_dir)

    def p(s):
        return dt.datetime.fromisoformat(s) if s else None

    open_items = [i for i in state.get("items", {}).values() if i["status"] == "open"]
    overdue = sorted((i for i in open_items if p(i["due_at"]) <= t_now), key=lambda i: i["due_at"])
    upcoming = sorted((i for i in open_items if p(i["due_at"]) > t_now), key=lambda i: i["due_at"])
    follow = {"overdue": overdue, "upcoming": upcoming}
    summary = build_summary(sales, follow, health, elevate)
    parts = []

    # ticker
    tick = []
    if sales:
        for r in sorted(sales["stores"].values(), key=lambda r: r["store"]):
            a = pct(r["mtd"], r["mtdT"])
            if a is None:
                continue
            cls = "up" if a >= 100 else "dn"
            tick.append(f'<span>{esc(r["store"].upper())} <b>{inr(r["mtd"])}</b> '
                        f'<span class="{cls}">{"▲" if a >= 100 else "▼"} {a:.0f}%</span></span>')
    tick_html = "".join(tick) or "<span>Sales data not available</span>"
    parts.append(f'<div class="ticker"><div class="run">{tick_html}{tick_html}</div></div>')

    stamp = t_now.strftime("%a %d %b %Y · %I:%M %p").replace(" 0", " ")
    data_note = f"sales through {sales['last'].strftime('%d %b')}" if sales else "sales data missing"
    parts.append(f'<header><h1>WorkHub</h1><div class="meta">Updated {stamp} · {data_note} · '
                 f'mail &amp; Slack checked {esc((state.get("last_sync") or "never").replace("T", " ")[:16])}</div></header><main>')

    # brief
    note = feed.get("note")
    note_html = f'<p class="sub" style="margin:8px 0 0">{esc(note)}</p>' if note else ""
    parts.append('<section class="card s12 brief"><h2>Today in brief</h2><ul>'
                 + "".join(f"<li>{s}</li>" for s in summary) + f"</ul>{note_html}</section>")

    # sales
    if sales:
        rows = list(sales["stores"].values())
        tg = [r for r in rows if r["mtdT"]]          # achievement only over stores that have a target
        untargeted = sum(r["mtd"] for r in rows if not r["mtdT"])
        mtd = sum(r["mtd"] for r in tg)
        mtd_t = sum(r["mtdT"] for r in tg)
        month_t = sum(r["monthT"] or 0 for r in tg)
        proj = sum(r["proj"] for r in tg)
        yday = sum(r["yday"] for r in tg)
        yday_t = sum(r["ydayT"] or 0 for r in tg)
        a, pa, ya = pct(mtd, mtd_t), pct(proj, month_t), pct(yday, yday_t)
        regions = {}
        for r in rows:
            g = regions.setdefault(r["region"], {"mtd": 0, "mtdT": 0})
            g["mtd"] += r["mtd"]
            g["mtdT"] += r["mtdT"] or 0
        reg_rows = "".join(
            f'<tr><td>{esc(k)}</td><td class="n">{inr(v["mtd"])}</td><td class="n">{inr(v["mtdT"])}</td>'
            f'<td class="n {status_cls(pct(v["mtd"], v["mtdT"]))}">{(pct(v["mtd"], v["mtdT"]) or 0):.0f}%{bar(pct(v["mtd"], v["mtdT"]))}</td></tr>'
            if v["mtdT"] else f'<tr><td>{esc(k)}</td><td class="n">{inr(v["mtd"])}</td><td class="n">no target</td><td></td></tr>'
            for k, v in sorted(regions.items()))
        parts.append(
            f'<section class="card s8"><h2>Sales month-to-date <span>day {sales["last"].day} of {sales["days"]}</span></h2>'
            f'<div class="kpis"><div><div class="big">{inr(mtd)}</div><div class="sub">vs MTD target {inr(mtd_t)} · '
            f'<b class="{status_cls(a)}">{(a or 0):.0f}%</b></div></div>'
            f'<div><div class="big">{inr(proj)}</div><div class="sub">projected month · target {inr(month_t)} · '
            f'<b class="{status_cls(pa)}">{(pa or 0):.0f}%</b></div></div>'
            f'<div><div class="big">{inr(yday)}</div><div class="sub">{sales["last"].strftime("%d %b")} · day target {inr(yday_t)} · '
            f'<b class="{status_cls(ya)}">{(ya or 0):.0f}%</b></div></div></div>'
            f'<table><tr><th>Region</th><th class="n">MTD</th><th class="n">MTD target</th><th class="n">Achieved</th></tr>{reg_rows}</table>'
            f'<p class="sub" style="margin:8px 0 0">{f"{inr(untargeted)} from stores with no target this month is left out of the % figures. " if untargeted else ""}Projection is straight-line (MTD × days in month ÷ days so far); early in the month it swings a lot.</p></section>')
        ranked = sorted((r for r in rows if r["mtdT"] and r["region"] != "Online"), key=lambda r: r["mtd"] / r["mtdT"])

        def srow(r):
            x = r["mtd"] / r["mtdT"] * 100
            return (f'<tr><td>{esc(r["store"])}<div class="sub">{esc(r["region"])}</div></td><td class="n">{inr(r["mtd"])}</td>'
                    f'<td class="n {status_cls(x)}">{x:.0f}%{bar(x)}</td></tr>')
        parts.append('<section class="card s4"><h2>Stores furthest behind</h2><table>'
                     '<tr><th>Store</th><th class="n">MTD</th><th class="n">vs target</th></tr>'
                     + "".join(srow(r) for r in ranked[:6]) + '</table><h2 style="margin-top:14px">Leading</h2><table>'
                     + "".join(srow(r) for r in ranked[::-1][:3]) + "</table></section>")
    else:
        parts.append('<section class="card s12"><h2>Sales</h2><p class="empty">Could not read index.html from the repo.</p></section>')

    # needs you
    labels = {"approval_group": "Approvals", "slack": "Slack", "gmail_inbound": "Reply needed",
              "gmail_sent": "Waiting on them", "escalations": "Escalations", "manual": "Reminder"}

    def item_html(i):
        started = p(i["started_at"])
        age = t_now - started
        hrs = int(age.total_seconds() // 3600)
        age_s = f"{hrs // 24}d" if hrs >= 48 else f"{hrs}h"
        who = f'{esc(i["who"])} · ' if i.get("who") else ""
        det = f' · {esc(i["detail"])}' if i.get("detail") and i["source"] in ("approval_group", "escalations", "manual") else ""
        ctx = f'<div class="ctx">{esc(i["context"])}</div>' if i.get("context") else ""
        if token:  # app mode: click the item to open its panel (context, thread, Open / Done / Snooze / Reply)
            ext = f' <a class="ext" href="{esc(i["link"])}" target="_blank" title="Open in Gmail / Slack">↗</a>' if i.get("link") else ""
            return (f'<div class="item click" data-id="{esc(i["id"])}"><span class="pill">{labels.get(i["source"], i["source"])}</span> '
                    f'<span class="t">{esc(i["title"])}</span>{ext}<div class="w">{who}{age_s} old{det}</div>{ctx}'
                    f'<div class="panel" hidden></div></div>')
        title = f'<a href="{esc(i["link"])}">{esc(i["title"])}</a>' if i.get("link") else esc(i["title"])
        return (f'<div class="item"><span class="pill">{labels.get(i["source"], i["source"])}</span> '
                f'<span class="t">{title}</span><div class="w">{who}{age_s} old{det}</div>{ctx}</div>')
    first = [i for i in overdue if i["source"] in ("approval_group", "slack", "gmail_inbound", "escalations", "manual")]
    waiting = [i for i in overdue if i["source"] == "gmail_sent"]
    parts.append(
        f'<section class="card s6"><h2>Needs you now <span>{len(first)}</span></h2>'
        + ("".join(item_html(i) for i in first) or '<p class="empty">Nothing waiting on you.</p>')
        + (f'<h2 style="margin-top:14px">Coming due <span>{len(upcoming)}</span></h2>'
           + "".join(item_html(i) for i in upcoming[:5]) if upcoming else "")
        + "</section>")
    parts.append(
        f'<section class="card s6"><h2>Waiting on others <span>{len(waiting)}</span></h2>'
        + ("".join(item_html(i) for i in waiting[:12]) or '<p class="empty">Nobody owes you a reply.</p>')
        + (f'<p class="sub">+{len(waiting) - 12} more</p>' if len(waiting) > 12 else "")
        + "</section>")

    # calendar
    cal = feed.get("calendar")
    if cal is None:
        cal_html = '<p class="empty">Calendar not loaded yet (fills on the next hourly check).</p>'
    elif not cal:
        cal_html = '<p class="empty">No meetings today.</p>'
    else:
        cal_html = "".join(
            f'<div class="item"><span class="t">{esc(e.get("time", ""))}</span> {esc(e.get("title", ""))}'
            f'<div class="w">{esc(e.get("with", ""))}</div></div>' for e in cal)
    parts.append(f'<section class="card s4"><h2>Today\'s calendar</h2>{cal_html}</section>')

    # health
    h_rows = []
    for key, label in (("nps", "NPS"), ("fit", "Fit")):
        h = health.get(key)
        if not h or h["net"][0] is None:
            continue
        prev = h["netPrev"][0]
        delta = "" if prev is None else (f' <span class="{"good" if h["net"][0] >= prev else "bad"}">'
                                         f'{"▲" if h["net"][0] >= prev else "▼"} {abs(h["net"][0] - prev):.1f}</span>')
        worst = ", ".join(f"{esc(s)} {v:.0f}" for v, s, _ in h["worst"])
        h_rows.append(f'<div class="item"><span class="t">{label} · {esc(h["cur"]["label"])} ({esc(h["cur"].get("range", ""))})</span>'
                      f'<div class="big" style="font-size:24px">{h["net"][0]:.1f}{delta}</div>'
                      f'<div class="w">{h["net"][1]} replies · lowest: {worst or "–"}</div></div>')
    esc_open = [i for i in open_items if i["source"] == "escalations"]
    if esc_open:
        h_rows.append(f'<div class="item"><span class="t">Escalations</span><div class="w">{esc(esc_open[0]["title"])}</div></div>')
    parts.append('<section class="card s4"><h2>Customer health</h2>'
                 + ("".join(h_rows) or '<p class="empty">No NPS data.</p>') + "</section>")

    # elevate
    if elevate:
        e_rows = "".join(
            f'<tr><td>{esc(c)}</td><td class="n">{v["on"]} / {v["n"]}</td>'
            f'<td class="n">{bar(pct(v["on"], v["n"]) or 0)}</td><td class="n sub">{v["nodata"] or ""}</td></tr>'
            for c, v in elevate["cohorts"].items())
        parts.append(f'<section class="card s4"><h2>Project Elevate <span>day {elevate["dayNo"]} of {elevate["len"]}</span></h2>'
                     f'<table><tr><th>Lever</th><th class="n">At Dec target</th><th></th><th class="n">no data</th></tr>{e_rows}</table>'
                     f'<p class="sub" style="margin:8px 0 0">As of {elevate["day"].strftime("%d %b")} · '
                     f'<a href="https://vaikanha123.github.io/BSC_Dashboard/elevate.html">open Elevate page</a></p></section>')

    # automations
    tasks = feed.get("tasks")
    if tasks:
        def trow(tk):
            ok = tk.get("ok")
            cls = "bg-good" if ok else "bg-bad" if ok is False else "bg-warn"
            return (f'<div class="item"><span class="dot {cls}"></span><span class="t">{esc(tk.get("name"))}</span>'
                    f'<div class="w">last run {esc(tk.get("last_run", "–"))}{(" · " + esc(tk["note"])) if tk.get("note") else ""}</div></div>')
        auto = "".join(trow(tk) for tk in tasks)
    else:
        auto = '<p class="empty">Fills on the next hourly check.</p>'
    parts.append(f'<section class="card s4"><h2>Automations</h2>{auto}</section>')

    # links
    links = [("Main dashboard", "index.html"), ("Store briefing", "store-briefing.html"), ("Store audit", "store-audit.html"),
             ("Stylist tracker", "stylist-weekly-tracker.html"), ("West MTD", "west-mtd.html"), ("Elevate", "elevate.html")]
    parts.append('<section class="card s12"><h2>Dashboards</h2>' + " · ".join(
        f'<a href="https://vaikanha123.github.io/BSC_Dashboard/{u}">{n}</a>' for n, u in links) + "</section>")
    parts.append("</main>")
    if token:
        parts.append(f"<script>const WH_TOKEN={json.dumps(token)};</script><script>{APP_JS}</script>")

    refresh = "" if token else '<meta http-equiv="refresh" content="300">'  # app mode must not reload mid-reply
    return ('<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
            f'{refresh}<title>WorkHub</title>'
            f"<style>{CSS}</style></head><body>" + "".join(parts) + "</body></html>")


def write(state, data_dir, out_path, repo=None):
    page = render(state, data_dir, repo or DEFAULT_REPO)  # static fallback copy; the live app is workhub_server.py
    tmp = out_path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(page)
    os.replace(tmp, out_path)
