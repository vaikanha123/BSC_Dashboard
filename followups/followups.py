"""BSC follow-up reminders: per-item timers that pop an always-on-top reminder window when they run out.

(Windows toast notifications were tried first: their buttons never reached the script on this laptop.)

All state lives in %LOCALAPPDATA%\\BSCFollowups (never in git: it holds email subjects and names).

Subcommands
  sync <observations.json>   merge what the hourly Claude collector found (new items, replies that closed items)
  check                      pop a notification for every item whose timer has run out (run every 15 min)
  action <uri>               handle a notification button: bscfollowup:done/<id>, bscfollowup:snooze/<id>, bscfollowup:list
  add --title T --due "YYYY-MM-DD HH:MM" [--who W] [--link URL]   manual "remind me" item
  done <id> / snooze <id> [hours]
  open-items [--source S]    JSON of open items (the collector uses it to re-check old ones)
  list                       print open items
  popup <ids>                the reminder window (started by check)
"""
import argparse
import datetime as dt
import hashlib
import html
import json
import os
import subprocess
import sys
import time
import webbrowser

DATA = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "BSCFollowups")
STATE = os.path.join(DATA, "state.json")
CONFIG = os.path.join(DATA, "config.json")
LOCK = os.path.join(DATA, "state.lock")
LOG = os.path.join(DATA, "followups.log")
LIST_HTML = os.path.join(DATA, "workhub.html")

DEFAULT_CONFIG = {
    "work_hours": [10, 19],            # pop-ups only between these hours (local time)
    "work_days": [0, 1, 2, 3, 4, 5],   # Mon=0 ... Sun=6
    "timer_hours": {                    # how long each kind of item waits before popping
        "gmail_sent": 48,
        "gmail_inbound": 24,
        "slack": 4,
        "escalations": 0,
        "approval_group": 0,
        "manual": 0,
    },
    "work_hour_timers": ["slack"],     # these timers count only work hours
    "repeat_hours": 4,                 # an ignored pop-up comes back after this long
    "snooze_hours": 4,
}

VERIFY_SOURCES = ("gmail_sent", "gmail_inbound")
VERIFY_WINDOW = dt.timedelta(minutes=65)

LABELS = {
    "gmail_sent": "No reply",
    "gmail_inbound": "You haven't replied",
    "slack": "Slack, not answered",
    "escalations": "Escalations",
    "approval_group": "Approvals waiting",
    "manual": "Reminder",
}


# ---------- storage ----------
def now():
    return dt.datetime.now().replace(microsecond=0)


def iso(t):
    return t.isoformat(timespec="seconds") if t else None


def parse(s):
    if not s:
        return None
    t = dt.datetime.fromisoformat(str(s).replace("Z", "+00:00"))
    if t.tzinfo:
        t = t.astimezone().replace(tzinfo=None)
    return t


def log(msg):
    os.makedirs(DATA, exist_ok=True)
    with open(LOG, "a", encoding="utf-8") as f:
        f.write(f"{iso(now())} {msg}\n")


def load_config():
    os.makedirs(DATA, exist_ok=True)
    if not os.path.exists(CONFIG):
        with open(CONFIG, "w", encoding="utf-8") as f:
            json.dump(DEFAULT_CONFIG, f, indent=2)
    with open(CONFIG, encoding="utf-8") as f:
        cfg = json.load(f)
    merged = json.loads(json.dumps(DEFAULT_CONFIG))
    for k, v in cfg.items():
        if isinstance(v, dict):
            merged[k].update(v)
        else:
            merged[k] = v
    return merged


class Locked:
    def __enter__(self):
        os.makedirs(DATA, exist_ok=True)
        for _ in range(100):
            try:
                self.fd = os.open(LOCK, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                return self
            except FileExistsError:
                try:
                    if time.time() - os.path.getmtime(LOCK) > 60:
                        os.remove(LOCK)
                        continue
                except OSError:
                    pass
                time.sleep(0.1)
        raise SystemExit("state is locked")

    def __exit__(self, *a):
        os.close(self.fd)
        try:
            os.remove(LOCK)
        except OSError:
            pass


def load_state():
    if not os.path.exists(STATE):
        return {"items": {}}
    with open(STATE, encoding="utf-8") as f:
        return json.load(f)


def save_state(state):
    tmp = STATE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(state, f, indent=1, ensure_ascii=False)
    os.replace(tmp, STATE)
    write_list_html(state)


def item_id(key):
    return hashlib.sha1(key.encode("utf-8")).hexdigest()[:10]


def gmail_link(url):
    """Make a Gmail thread link that opens the thread itself, not the inbox.

    '/mail/?authuser=<email>#...' redirects to the account's mailbox and drops everything after '#', so the
    inbox opens instead of the email. Putting the account in the path ('/mail/u/<email>/') avoids the redirect.
    The thread is addressed as 'thread-f:<decimal id>', the form Gmail's own links use."""
    import re
    # Gmail only accepts the account's sign-in NUMBER in the path (an email there gives a 404).
    # The BSC account is /u/0/ in Vaibhav's Chrome (tested 2026-12-03); config key gmail_account overrides.
    acct = str(load_config().get("gmail_account", 0))
    url = re.sub(r"mail\.google\.com/mail/(?:\?authuser=[^#&]+|u/[^/#?]+/)#", f"mail.google.com/mail/u/{acct}/#", url or "")
    m = re.search(r"mail\.google\.com/mail/u/[^/#?]+/#all/(?:thread-f:)?([0-9a-fA-F]+)$", url)
    if not m:
        return url
    tid = m.group(1)
    dec = tid if not re.search(r"[a-fA-F]", tid) and len(tid) > 17 else str(int(tid, 16))
    return f"https://mail.google.com/mail/u/{acct}/#all/thread-f:{dec}"


# ---------- timers ----------
def in_work_time(t, cfg):
    h0, h1 = cfg["work_hours"]
    return t.weekday() in cfg["work_days"] and h0 <= t.hour < h1


def add_work_hours(start, hours, cfg):
    """Move forward `hours` of work time from `start` (in 15-minute steps)."""
    h0, h1 = cfg["work_hours"]
    t = start
    remaining = dt.timedelta(hours=hours)
    step = dt.timedelta(minutes=15)
    guard = 0
    while remaining > dt.timedelta(0) and guard < 10000:
        guard += 1
        if in_work_time(t, cfg):
            remaining -= step
        t += step
    return t


def compute_due(source, started, hours, cfg):
    if source in cfg["work_hour_timers"]:
        return add_work_hours(started, hours, cfg)
    return started + dt.timedelta(hours=hours)


def gmail_id_time(msg_id):
    """Gmail hex ids carry the message time: int(id,16) >> 20 = epoch ms."""
    return dt.datetime.fromtimestamp((int(msg_id, 16) >> 20) / 1000).replace(microsecond=0)


def fmt_age(delta):
    mins = int(delta.total_seconds() // 60)
    if mins < 60:
        return f"{mins} min"
    hrs = mins // 60
    if hrs < 48:
        return f"{hrs} hrs"
    return f"{hrs // 24} days"


# ---------- sync ----------
def cmd_sync(path):
    cfg = load_config()
    with open(path, encoding="utf-8") as f:
        obs = json.load(f)
    rows = obs["items"] if isinstance(obs, dict) else obs
    added = closed = reopened = updated = 0
    with Locked():
        state = load_state()
        items = state["items"]
        t_now = now()
        # Gmail ids grow with time, so comparing hex ids tells who wrote last in a thread.
        mine = {k: int(v, 16) for k, v in (obs.get("gmail_mine") or {}).items()} if isinstance(obs, dict) else {}
        if isinstance(obs, dict) and obs.get("approval_requests") is not None:
            min_age = dt.timedelta(hours=cfg["timer_hours"].get("gmail_inbound", 24))
            waiting = []
            for r in obs["approval_requests"]:
                theirs = int(r["msg_id"], 16)
                if mine.get(r["thread"], 0) > theirs:
                    continue  # you answered after their latest message
                t = gmail_id_time(r["msg_id"])
                if t_now - t >= min_age:
                    waiting.append((t, r))
            day = t_now.date().isoformat()
            if waiting:
                waiting.sort(key=lambda x: x[0])
                counts = {}
                for _, r in waiting:
                    counts[r.get("who", "?")] = counts.get(r.get("who", "?"), 0) + 1
                top = ", ".join(f"{w} {c}" for w, c in sorted(counts.items(), key=lambda x: -x[1])[:3])
                rows = list(rows) + [{
                    "source": "approval_group", "key": f"approvals:{day}",
                    "title": f"{len(waiting)} refund / credit-note requests waiting for your approval",
                    "who": "", "detail": f"Oldest {fmt_age(t_now - waiting[0][0])} · from {top}",
                    "started_at": iso(t_now), "hours": 0,
                    "link": obs.get("approval_link", ""),
                }]
            else:
                rows = list(rows) + [{"source": "approval_group", "key": f"approvals:{day}", "resolved": True}]
        checked_keys = set()
        for o in rows:
            if o.get("link"):
                o = dict(o, link=gmail_link(o["link"]))
            key = o["key"]
            src = o["source"]
            iid = item_id(key)
            if o.get("checked"):
                checked_keys.add(iid)
            if src == "gmail_inbound" and not o.get("resolved") and o.get("thread") and o.get("msg_id"):
                if mine.get(o["thread"], 0) > int(o["msg_id"], 16):
                    o = dict(o, resolved=True)
            observed = parse(o.get("started_at")) or (gmail_id_time(o["msg_id"]) if o.get("msg_id") else None)
            started = observed or t_now
            hours = o.get("hours", cfg["timer_hours"].get(src, 24))
            resolved = bool(o.get("resolved"))
            it = items.get(iid)
            if it is None:
                if resolved or o.get("checked"):
                    continue
                items[iid] = {
                    "id": iid, "key": key, "source": src,
                    "title": o.get("title", ""), "who": o.get("who", ""),
                    "link": o.get("link", ""), "detail": o.get("detail", ""), "context": o.get("context", ""),
                    "started_at": iso(started),
                    "due_at": iso(parse(o["due_at"]) if o.get("due_at") else compute_due(src, started, hours, cfg)),
                    "status": "open", "snooze_until": None, "last_popped": None, "pops": 0,
                    "created_at": iso(t_now),
                }
                added += 1
                continue
            for fld in ("title", "who", "link", "detail", "context"):
                if o.get(fld):
                    it[fld] = o[fld]
            if resolved:
                if it["status"] == "open":
                    it["status"] = "closed"
                    it["closed_at"] = iso(t_now)
                    closed += 1
                continue
            prev_start = parse(it["started_at"])
            if src in ("approval_group", "escalations"):
                if it["status"] == "closed":
                    it["status"] = "open"  # came back the same day
                continue
            if observed and observed > prev_start + dt.timedelta(minutes=1):
                # newer activity (e.g. you chased again): restart the timer
                it["started_at"] = iso(started)
                it["due_at"] = iso(compute_due(src, started, hours, cfg))
                it["last_popped"] = None
                if it["status"] != "open":
                    it["status"] = "open"
                    reopened += 1
                else:
                    updated += 1
            elif o.get("due_at") and it["status"] == "open":
                it["due_at"] = iso(parse(o["due_at"]))
        for iid in checked_keys:
            if iid in items:
                items[iid]["last_checked"] = iso(t_now)
        # forget closed/done items after 30 days
        cutoff = t_now - dt.timedelta(days=30)
        for iid in [i for i, it in items.items() if it["status"] != "open"
                    and parse(it.get("closed_at") or it["started_at"]) < cutoff]:
            del items[iid]
        state["last_sync"] = iso(t_now)
        if isinstance(obs, dict) and obs.get("daily"):
            state["last_daily"] = t_now.date().isoformat()
        save_state(state)
    msg = f"sync: +{added} new, {closed} closed, {reopened} reopened, {updated} timers restarted, {sum(1 for i in items.values() if i['status']=='open')} open"
    log(msg)
    print(msg)


# ---------- notifications ----------
def esc(s):
    return html.escape(str(s or ""), quote=True)


POPUP_PID = os.path.join(DATA, "popup.pid")


def pid_alive(pid):
    """True if a Windows process with this pid is still running (never signals it)."""
    import ctypes
    k = ctypes.windll.kernel32
    h = k.OpenProcess(0x1000, False, int(pid))  # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return False
    code = ctypes.c_ulong()
    ok = k.GetExitCodeProcess(h, ctypes.byref(code))
    k.CloseHandle(h)
    return bool(ok) and code.value == 259  # STILL_ACTIVE


def popup_open():
    try:
        with open(POPUP_PID) as f:
            return pid_alive(int(f.read().strip()))
    except (OSError, ValueError):
        return False


def item_lines(it, t_now):
    started = parse(it["started_at"])
    label = LABELS.get(it["source"], "Follow up")
    if it["source"] in ("gmail_sent", "gmail_inbound", "slack"):
        head = f"{label} for {fmt_age(t_now - started)}" + (f" \u00b7 {it['who']}" if it.get("who") else "")
    else:
        head = label
    detail = it.get("detail") or f"Since {started.strftime('%a %d %b, %I:%M %p')}"
    return head, it["title"], detail


def ensure_server():
    """Start the WorkHub app (http://127.0.0.1:8765) if it is not running."""
    import socket
    try:
        with socket.create_connection(("127.0.0.1", 8765), timeout=1):
            return
    except OSError:
        pass
    srv = os.path.join(os.path.dirname(os.path.abspath(__file__)), "workhub_server.py")
    if not os.path.exists(srv):
        return
    pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    subprocess.Popen([pyw if os.path.exists(pyw) else sys.executable, srv],
                     creationflags=0x00000008 | 0x00000200, close_fds=True)


def cmd_check(force=False):
    ensure_server()
    cfg = load_config()
    t_now = now()
    if not force and not in_work_time(t_now, cfg):
        return
    if popup_open():
        return  # a reminder window is already on screen; due items wait until it is closed
    with Locked():
        state = load_state()
        due = []
        for it in state["items"].values():
            if it["status"] != "open" or parse(it["due_at"]) > t_now:
                continue
            if it.get("snooze_until") and parse(it["snooze_until"]) > t_now:
                continue
            lp = parse(it.get("last_popped"))
            if lp and t_now - lp < dt.timedelta(hours=cfg["repeat_hours"]):
                continue
            if it["source"] in VERIFY_SOURCES:
                # only pop an email once the collector has opened the thread close to the deadline
                lc = parse(it.get("last_checked"))
                if not lc or lc < parse(it["due_at"]) - VERIFY_WINDOW:
                    continue
            due.append(it)
        if not due:
            return
        due.sort(key=lambda i: i["due_at"])
        for it in due:
            it["last_popped"] = iso(t_now)
            it["pops"] = it.get("pops", 0) + 1
        save_state(state)
    pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    if not os.path.exists(pyw):
        pyw = sys.executable
    subprocess.Popen([pyw, os.path.abspath(__file__), "popup"] + [i["id"] for i in due],
                     creationflags=0x00000008 | 0x00000200, close_fds=True)  # detached, own group
    log(f"check: popup with {len(due)} items")


def cmd_popup(ids):
    """Always-on-top reminder window. Buttons act directly on the state file."""
    import tkinter as tk
    import winsound
    cfg = load_config()
    with open(POPUP_PID, "w") as f:
        f.write(str(os.getpid()))
    try:
        state = load_state()
        items = [state["items"][i] for i in ids if i in state["items"]]
        if not items:
            return
        t_now = now()
        BG, FG, MUTED, ACCENT = "#ffffff", "#1f1f1f", "#666666", "#b3261e"
        root = tk.Tk()
        root.title("WorkHub")
        root.configure(bg=BG)
        root.attributes("-topmost", True)
        root.resizable(False, False)
        hdr = tk.Label(root, bg=BG, fg=ACCENT, font=("Segoe UI", 12, "bold"), anchor="w")
        hdr.pack(fill="x", padx=14, pady=(12, 4))
        body = tk.Frame(root, bg=BG)
        body.pack(fill="x", padx=14)
        rows = []
        MAX = 6

        def refresh_header():
            n = len(rows)
            hdr.config(text=f"\u23f0 {n} follow-up{'s' if n != 1 else ''} due")
            if n == 0:
                root.destroy()

        def act(row, iid, verb):
            if verb == "done":
                set_status(iid, status="done")
            else:
                set_status(iid)
            row.destroy()
            rows.remove(row)
            refresh_header()

        def open_link(link):
            if link:
                webbrowser.open(link)
            else:
                webbrowser.open("http://127.0.0.1:8765/")

        for it in items[:MAX]:
            head, title, detail = item_lines(it, t_now)
            row = tk.Frame(body, bg=BG, highlightbackground="#dddddd", highlightthickness=1)
            row.pack(fill="x", pady=4)
            tk.Label(row, text=head, bg=BG, fg=MUTED, font=("Segoe UI", 9), anchor="w").pack(fill="x", padx=8, pady=(6, 0))
            tk.Label(row, text=title, bg=BG, fg=FG, font=("Segoe UI", 10, "bold"), anchor="w",
                     justify="left", wraplength=400).pack(fill="x", padx=8)
            tk.Label(row, text=detail, bg=BG, fg=MUTED, font=("Segoe UI", 9), anchor="w",
                     justify="left", wraplength=400).pack(fill="x", padx=8)
            btns = tk.Frame(row, bg=BG)
            btns.pack(fill="x", padx=8, pady=(4, 8))
            tk.Button(btns, text="Open", width=8, command=lambda l=it.get("link"): open_link(l)).pack(side="left")
            tk.Button(btns, text=f"Snooze {cfg['snooze_hours']:g} hrs", width=12,
                      command=lambda r=row, i=it["id"]: act(r, i, "snooze")).pack(side="left", padx=6)
            tk.Button(btns, text="Done", width=8,
                      command=lambda r=row, i=it["id"]: act(r, i, "done")).pack(side="left")
            rows.append(row)
        foot = tk.Frame(root, bg=BG)
        foot.pack(fill="x", padx=14, pady=(6, 12))
        more = len(items) - MAX
        tk.Button(foot, text=f"Open full list{f' (+{more} more)' if more > 0 else ''}",
                  command=lambda: open_link(None)).pack(side="left")
        tk.Button(foot, text=f"Remind me in {cfg['repeat_hours']:g} hrs", command=root.destroy).pack(side="right")
        refresh_header()
        root.update_idletasks()
        w, h = root.winfo_reqwidth(), root.winfo_reqheight()
        root.geometry(f"+{root.winfo_screenwidth() - w - 20}+{root.winfo_screenheight() - h - 70}")
        winsound.MessageBeep(winsound.MB_ICONASTERISK)
        log(f"popup shown: {len(rows)} items")
        root.mainloop()
    finally:
        try:
            os.remove(POPUP_PID)
        except OSError:
            pass


# ---------- actions ----------
def set_status(iid, status=None, snooze_hours=None):
    cfg = load_config()
    with Locked():
        state = load_state()
        it = state["items"].get(iid)
        if not it:
            log(f"action: unknown id {iid}")
            return
        if status:
            it["status"] = status
            it["closed_at"] = iso(now())
        if snooze_hours is not None or status is None:
            h = snooze_hours if snooze_hours is not None else cfg["snooze_hours"]
            it["snooze_until"] = iso(now() + dt.timedelta(hours=h))
        save_state(state)
        log(f"action: {iid} -> {status or 'snooze'}")


def cmd_action(uri):
    body = uri.split(":", 1)[1].strip("/") if ":" in uri else uri
    parts = body.split("/")
    verb = parts[0]
    if verb == "done" and len(parts) > 1:
        set_status(parts[1], status="done")
    elif verb == "snooze" and len(parts) > 1:
        set_status(parts[1])
    else:
        with Locked():
            write_list_html(load_state())
        webbrowser.open("file:///" + LIST_HTML.replace("\\", "/"))


def cmd_add(title, due, who, link):
    t_due = dt.datetime.strptime(due, "%Y-%m-%d %H:%M")
    key = f"manual:{title}:{due}"
    with Locked():
        state = load_state()
        iid = item_id(key)
        state["items"][iid] = {
            "id": iid, "key": key, "source": "manual", "title": title, "who": who or "",
            "link": link or "", "detail": f"Due {t_due.strftime('%a %d %b, %I:%M %p')}",
            "started_at": iso(now()), "due_at": iso(t_due), "status": "open",
            "snooze_until": None, "last_popped": None, "pops": 0, "created_at": iso(now()),
        }
        save_state(state)
    print(f"added {iid}: {title} (due {due})")


# ---------- list page ----------
def write_list_html(state):
    """WorkHub page (sales, follow-ups, calendar, health, Elevate). Falls back to a plain list if it fails."""
    try:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import workhub
        workhub.write(state, DATA, LIST_HTML, load_config().get("repo"))
        return
    except Exception as e:
        log(f"workhub page failed, wrote plain list: {e!r}")
    t_now = now()
    rows = sorted((i for i in state["items"].values() if i["status"] == "open"), key=lambda i: i["due_at"])
    trs = []
    for it in rows:
        due = parse(it["due_at"])
        overdue = due <= t_now
        status = f"overdue {fmt_age(t_now - due)}" if overdue else f"in {fmt_age(due - t_now)}"
        link = f'<a href="{esc(it["link"])}">open</a>' if it.get("link") else ""
        trs.append(
            f'<tr class="{"od" if overdue else ""}"><td>{esc(LABELS.get(it["source"], it["source"]))}</td>'
            f'<td>{esc(it["who"])}</td><td>{esc(it["title"])}</td>'
            f'<td>{esc(parse(it["started_at"]).strftime("%d %b %H:%M"))}</td><td>{status}</td><td>{link}</td>'
            f'<td><code>{it["id"]}</code></td></tr>')
    page = f"""<!doctype html><meta charset="utf-8"><title>WorkHub</title>
<style>body{{font:14px system-ui;margin:24px;background:#fff;color:#222}}table{{border-collapse:collapse;width:100%}}
td,th{{padding:6px 8px;border-bottom:1px solid #ddd;text-align:left;vertical-align:top}}tr.od td{{background:#fdecea}}
th{{font-weight:600;background:#f5f5f5}}@media(prefers-color-scheme:dark){{body{{background:#1b1b1b;color:#ddd}}th{{background:#2a2a2a}}tr.od td{{background:#4a2222}}td,th{{border-color:#444}}a{{color:#8ab4f8}}}}</style>
<h2>WorkHub · follow-ups: {len(rows)} open, {sum(1 for r in rows if parse(r["due_at"]) <= t_now)} overdue</h2>
<p>Updated {t_now.strftime("%a %d %b %I:%M %p")} · last check of mail/Slack {esc(state.get("last_sync") or "never")}</p>
<table><tr><th>Type</th><th>Who</th><th>What</th><th>Since</th><th>Timer</th><th></th><th>id</th></tr>{"".join(trs)}</table>"""
    with open(LIST_HTML, "w", encoding="utf-8") as f:
        f.write(page)


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    p = argparse.ArgumentParser()
    sub = p.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("sync"); s.add_argument("path")
    c = sub.add_parser("check"); c.add_argument("--force", action="store_true")
    a = sub.add_parser("action"); a.add_argument("uri")
    ad = sub.add_parser("add"); ad.add_argument("--title", required=True); ad.add_argument("--due", required=True)
    ad.add_argument("--who"); ad.add_argument("--link")
    d = sub.add_parser("done"); d.add_argument("id")
    sn = sub.add_parser("snooze"); sn.add_argument("id"); sn.add_argument("hours", nargs="?", type=float)
    o = sub.add_parser("open-items"); o.add_argument("--source")
    sub.add_parser("list")
    pp = sub.add_parser("popup"); pp.add_argument("ids", nargs="*")
    sub.add_parser("daily-due")
    sub.add_parser("to-verify")
    args = p.parse_args()
    try:
        if args.cmd == "sync":
            cmd_sync(args.path)
        elif args.cmd == "check":
            cmd_check(args.force)
        elif args.cmd == "action":
            cmd_action(args.uri)
        elif args.cmd == "add":
            cmd_add(args.title, args.due, args.who, args.link)
        elif args.cmd == "done":
            set_status(args.id, status="done")
        elif args.cmd == "snooze":
            set_status(args.id, snooze_hours=args.hours)
        elif args.cmd in ("open-items", "list"):
            st = load_state()
            rows = [i for i in st["items"].values() if i["status"] == "open"
                    and (args.cmd == "list" or not args.source or i["source"] == args.source)]
            if args.cmd == "list":
                for i in sorted(rows, key=lambda r: r["due_at"]):
                    print(f'{i["id"]}  due {i["due_at"]}  [{i["source"]}] {i["who"]}: {i["title"]}')
            else:
                print(json.dumps(rows, indent=1, ensure_ascii=False))
        elif args.cmd == "to-verify":
            # email items whose timer runs out within the hour (or already has) and that need a fresh look
            t_now = now()
            out = []
            for i in load_state()["items"].values():
                if i["status"] != "open" or i["source"] not in VERIFY_SOURCES:
                    continue
                due = parse(i["due_at"])
                if due > t_now + VERIFY_WINDOW:
                    continue
                lc = parse(i.get("last_checked"))
                if lc and lc >= due - VERIFY_WINDOW and t_now - lc < dt.timedelta(hours=4):
                    continue
                out.append({"key": i["key"], "source": i["source"], "thread": i["key"].split(":", 1)[1],
                            "title": i["title"], "who": i["who"]})
            out.sort(key=lambda r: r["key"])
            print(json.dumps(out[:5], indent=1, ensure_ascii=False))
        elif args.cmd == "daily-due":
            print("no" if load_state().get("last_daily") == now().date().isoformat() else "yes")
        elif args.cmd == "popup":
            cmd_popup(args.ids)
    except Exception as e:  # pythonw has no console: keep a trace
        log(f"ERROR {args.cmd}: {e!r}")
        raise


if __name__ == "__main__":
    main()
