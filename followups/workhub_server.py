"""WorkHub app: http://127.0.0.1:8765 — the WorkHub page with working buttons.

Click an item to see its context (latest messages of the email / Slack thread), then Open, Done, Snooze, or
Reply. Replies are sent straight from Vaibhav's own Gmail / Slack once he connects them on /setup:
  - Gmail: his own Google Cloud OAuth client (Desktop app) saved as secrets\\gmail_client.json, then
    "Connect Gmail" (scopes gmail.readonly + gmail.send). Refresh token kept in secrets\\gmail_token.json.
  - Slack: his own Slack app's user token (xoxp-, scopes chat:write + *:history + users:read), pasted on /setup,
    kept in secrets\\slack_token.txt.
Secrets live only in %LOCALAPPDATA%\\BSCFollowups\\secrets and are never logged or shown.

Safety: binds to 127.0.0.1 only; every API call needs the per-install token embedded in the page (a custom
header, so other websites cannot call it), and the Host header must be 127.0.0.1/localhost (DNS rebinding).

Run:  pythonw workhub_server.py      (followups.py check starts it if it is not running)
"""
import base64
import datetime as dt
import email.message
import email.utils
import html
import json
import os
import re
import secrets
import socket
import sys
import urllib.error
import urllib.parse
import urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import followups as F  # noqa: E402
import workhub as W  # noqa: E402

PORT = 8765
SECRETS = os.path.join(F.DATA, "secrets")
UI_TOKEN_FILE = os.path.join(SECRETS, "ui_token")
GMAIL_CLIENT = os.path.join(SECRETS, "gmail_client.json")
GMAIL_TOKEN = os.path.join(SECRETS, "gmail_token.json")
SLACK_TOKEN = os.path.join(SECRETS, "slack_token.txt")
REDIRECT = f"http://127.0.0.1:{PORT}/oauth/callback"
GMAIL_SCOPES = "https://www.googleapis.com/auth/gmail.readonly https://www.googleapis.com/auth/gmail.send"
GAPI = "https://gmail.googleapis.com/gmail/v1/users/me"
ALLOWED_HOSTS = {f"127.0.0.1:{PORT}", f"localhost:{PORT}"}


def ui_token():
    os.makedirs(SECRETS, exist_ok=True)
    if not os.path.exists(UI_TOKEN_FILE):
        with open(UI_TOKEN_FILE, "w") as f:
            f.write(secrets.token_urlsafe(24))
    with open(UI_TOKEN_FILE) as f:
        return f.read().strip()


TOKEN = ui_token()


# ------------------------------------------------------------------ http helpers
def http_json(url, data=None, headers=None, form=False, method=None):
    body = None
    hdrs = dict(headers or {})
    if data is not None:
        if form:
            body = urllib.parse.urlencode(data).encode()
            hdrs["Content-Type"] = "application/x-www-form-urlencoded"
        else:
            body = json.dumps(data).encode()
            hdrs["Content-Type"] = "application/json; charset=utf-8"
    req = urllib.request.Request(url, data=body, headers=hdrs, method=method)
    try:
        with urllib.request.urlopen(req, timeout=20) as r:
            return json.loads(r.read().decode("utf-8") or "{}")
    except urllib.error.HTTPError as e:
        detail = e.read().decode("utf-8", "replace")[:300]
        raise RuntimeError(f"{e.code} from {urllib.parse.urlparse(url).netloc}: {detail}")


# ------------------------------------------------------------------ Gmail
def gmail_client():
    if not os.path.exists(GMAIL_CLIENT):
        return None
    with open(GMAIL_CLIENT, encoding="utf-8") as f:
        c = json.load(f)
    return c.get("installed") or c.get("web")


def gmail_connected():
    return os.path.exists(GMAIL_TOKEN) and gmail_client() is not None


_gmail_access = {"token": None, "exp": dt.datetime.min}


def gmail_access_token():
    if _gmail_access["token"] and dt.datetime.now() < _gmail_access["exp"]:
        return _gmail_access["token"]
    c = gmail_client()
    with open(GMAIL_TOKEN, encoding="utf-8") as f:
        refresh = json.load(f)["refresh_token"]
    r = http_json("https://oauth2.googleapis.com/token", {
        "client_id": c["client_id"], "client_secret": c["client_secret"],
        "refresh_token": refresh, "grant_type": "refresh_token"}, form=True)
    _gmail_access["token"] = r["access_token"]
    _gmail_access["exp"] = dt.datetime.now() + dt.timedelta(seconds=int(r.get("expires_in", 3600)) - 120)
    return _gmail_access["token"]


def gapi(path, data=None):
    return http_json(GAPI + path, data, headers={"Authorization": f"Bearer {gmail_access_token()}"})


_me = {}


def gmail_me():
    if "email" not in _me:
        _me["email"] = gapi("/profile")["emailAddress"].lower()
    return _me["email"]


def hdr(msg, name):
    for h in msg.get("payload", {}).get("headers", []):
        if h["name"].lower() == name.lower():
            return h["value"]
    return ""


def plain_body(payload):
    """First text/plain part, decoded."""
    if payload.get("mimeType") == "text/plain" and payload.get("body", {}).get("data"):
        return base64.urlsafe_b64decode(payload["body"]["data"] + "==").decode("utf-8", "replace")
    for part in payload.get("parts", []) or []:
        t = plain_body(part)
        if t:
            return t
    return ""


def strip_quoted(text):
    out = []
    for line in text.splitlines():
        if line.startswith(">") or re.match(r"^On .{5,200} wrote:\s*$", line) or line.strip() == "-----Original Message-----":
            break
        if re.match(r"^From: .+", line) and out:
            break
        out.append(line)
    t = "\n".join(out).strip()
    t = re.sub(r"\n{3,}", "\n\n", t)
    return t[:1500] + ("…" if len(t) > 1500 else "")


def addr_list(value):
    return [a for _, a in email.utils.getaddresses([value]) if a]


def name_of(value):
    n, a = email.utils.parseaddr(value)
    return n or a


def gmail_thread(thread_id):
    meta = "&".join(f"metadataHeaders={h}" for h in ("From", "To", "Cc", "Subject", "Message-ID", "References", "Date"))
    t = gapi(f"/threads/{thread_id}?format=metadata&{meta}")
    return t.get("messages", [])


def gmail_item_detail(it):
    tid = it["key"].split(":", 1)[1]
    msgs = gmail_thread(tid)
    if not msgs:
        return {"messages": [], "note": "Thread not found in Gmail."}
    me = gmail_me()
    shown = []
    for m in msgs[-3:]:
        when = dt.datetime.fromtimestamp(int(m["internalDate"]) / 1000).strftime("%d %b, %I:%M %p")
        shown.append({"from": name_of(hdr(m, "From")), "when": when, "text": m.get("snippet", "")})
    # full text of the latest message instead of its snippet
    last = msgs[-1]
    full = gapi(f"/messages/{last['id']}?format=full")
    body = strip_quoted(plain_body(full.get("payload", {})))
    if body:
        shown[-1]["text"] = body
    last_from = addr_list(hdr(last, "From"))
    mine = bool(last_from) and last_from[0].lower() == me
    if mine:  # follow-up nudge on my own mail: same recipients again
        to = addr_list(hdr(last, "To"))
        cc = addr_list(hdr(last, "Cc"))
    else:
        to = last_from
        cc = [a for a in addr_list(hdr(last, "To")) + addr_list(hdr(last, "Cc")) if a.lower() != me and a not in to]
    preview = ", ".join(to) + (f" · cc {len(cc)} people (Reply all)" if cc else "")
    return {"messages": shown, "reply_to": preview,
            "reply_hint": "Write a follow-up…" if mine else "Write your reply…"}


def gmail_send_reply(it, text, reply_all):
    tid = it["key"].split(":", 1)[1]
    msgs = gmail_thread(tid)
    last = msgs[-1]
    me = gmail_me()
    last_from = addr_list(hdr(last, "From"))
    mine = bool(last_from) and last_from[0].lower() == me
    if mine:
        to, cc = addr_list(hdr(last, "To")), addr_list(hdr(last, "Cc"))
    else:
        to = last_from
        cc = [a for a in addr_list(hdr(last, "To")) + addr_list(hdr(last, "Cc")) if a.lower() != me and a not in to]
    if not reply_all:
        cc = []
    subject = hdr(last, "Subject") or it["title"]
    if not subject.lower().startswith("re:"):
        subject = "Re: " + subject
    m = email.message.EmailMessage()
    m["To"] = ", ".join(to)
    if cc:
        m["Cc"] = ", ".join(cc)
    m["Subject"] = subject
    mid = hdr(last, "Message-ID")
    if mid:
        m["In-Reply-To"] = mid
        m["References"] = (hdr(last, "References") + " " + mid).strip()
    m.set_content(text)
    raw = base64.urlsafe_b64encode(m.as_bytes()).decode()
    gapi("/messages/send", {"raw": raw, "threadId": tid})
    F.log(f"reply sent on {it['id']} (gmail, {len(to)} to, {len(cc)} cc)")
    return "Reply sent" if not mine else "Follow-up sent"


# ------------------------------------------------------------------ Slack
def slack_token():
    if not os.path.exists(SLACK_TOKEN):
        return None
    with open(SLACK_TOKEN, encoding="utf-8") as f:
        return f.read().strip() or None


def sapi(method, params=None, post=None):
    tok = slack_token()
    url = f"https://slack.com/api/{method}" + ("?" + urllib.parse.urlencode(params) if params else "")
    r = http_json(url, post, headers={"Authorization": f"Bearer {tok}"})
    if not r.get("ok"):
        raise RuntimeError(f"Slack {method}: {r.get('error')}")
    return r


_names = {}


def slack_name(uid):
    if uid not in _names:
        try:
            u = sapi("users.info", {"user": uid})["user"]
            _names[uid] = u.get("profile", {}).get("display_name") or u.get("real_name") or uid
        except Exception:
            _names[uid] = uid
    return _names[uid]


def slack_parts(it):
    _, channel, ts = it["key"].split(":", 2)
    return channel, ts


def slack_item_detail(it):
    channel, ts = slack_parts(it)
    r = sapi("conversations.replies", {"channel": channel, "ts": ts, "limit": 20})
    msgs = r.get("messages", [])
    shown = []
    for m in [msgs[0]] + msgs[1:][-3:] if msgs else []:
        text = re.sub(r"<@(\w+)(\|[^>]*)?>", lambda x: "@" + slack_name(x.group(1)), m.get("text", ""))
        when = dt.datetime.fromtimestamp(float(m["ts"])).strftime("%d %b, %I:%M %p")
        shown.append({"from": slack_name(m.get("user", "")) if m.get("user") else "bot", "when": when, "text": text[:1500]})
    return {"messages": shown, "reply_to": "reply in this Slack thread", "reply_hint": "Write your Slack reply…"}


def slack_send_reply(it, text):
    channel, ts = slack_parts(it)
    sapi("chat.postMessage", post={"channel": channel, "thread_ts": ts, "text": text})
    F.log(f"reply sent on {it['id']} (slack)")
    return "Reply posted in Slack"


# ------------------------------------------------------------------ item actions
def get_item(iid):
    it = F.load_state()["items"].get(iid)
    if not it:
        raise KeyError("item not found (it may have been closed)")
    return it


def item_detail(iid):
    it = get_item(iid)
    cfg = F.load_config()
    d = {"id": it["id"], "source": it["source"], "title": it["title"], "link": it.get("link", ""),
         "context": it.get("context", ""), "snooze_hours": f"{cfg['snooze_hours']:g}", "messages": [],
         "can_reply": False}
    try:
        if it["source"] in ("gmail_sent", "gmail_inbound"):
            if gmail_connected():
                d.update(gmail_item_detail(it))
                d["can_reply"] = True
            else:
                d["reply_blocked"] = "Connect Gmail on the Setup page to see the thread and reply from here."
        elif it["source"] == "slack":
            if slack_token():
                d.update(slack_item_detail(it))
                d["can_reply"] = True
            else:
                d["reply_blocked"] = "Connect Slack on the Setup page to see the thread and reply from here."
        elif it.get("detail"):
            d["note"] = it["detail"]
    except Exception as e:
        d["note"] = f"Could not load the thread: {e}"
        F.log(f"detail failed for {iid}: {e!r}")
    return d


def send_reply(iid, text, reply_all):
    it = get_item(iid)
    if it["source"] in ("gmail_sent", "gmail_inbound"):
        if not gmail_connected():
            raise RuntimeError("Gmail is not connected (Setup page)")
        msg = gmail_send_reply(it, text, reply_all)
    elif it["source"] == "slack":
        if not slack_token():
            raise RuntimeError("Slack is not connected (Setup page)")
        msg = slack_send_reply(it, text)
    else:
        raise RuntimeError("this item has nothing to reply to")
    # After replying: something I had to answer is done; a nudge on my own mail restarts its timer.
    if it["source"] == "gmail_sent":
        with F.Locked():
            st = F.load_state()
            x = st["items"][iid]
            cfg = F.load_config()
            x["started_at"] = F.iso(F.now())
            x["due_at"] = F.iso(F.compute_due("gmail_sent", F.now(), cfg["timer_hours"]["gmail_sent"], cfg))
            x["last_popped"] = None
            x["last_checked"] = None
            F.save_state(st)
    else:
        F.set_status(iid, status="done")
    return msg


# ------------------------------------------------------------------ setup page
def setup_page(msg=""):
    c = gmail_client()
    g = ("Connected" if gmail_connected() else "Client file found, not connected yet" if c
         else "Not set up: save your OAuth client file as secrets\\gmail_client.json")
    s = "Connected" if slack_token() else "Not connected"
    folder = html.escape(SECRETS)
    connect = (f'<a class="b" href="/oauth/start?t={TOKEN}">Connect Gmail</a>' if c else "")
    return f"""<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>WorkHub setup</title><style>{W.CSS}
.wrap{{max-width:760px;margin:0 auto;padding:24px 16px}}.b{{display:inline-block;padding:6px 14px;border-radius:6px;background:var(--accent);color:#fff}}
input[type=password]{{width:100%;padding:8px;border-radius:6px;border:1px solid var(--line);background:var(--card);color:var(--ink);font:inherit}}
code{{background:var(--chip);padding:1px 5px;border-radius:4px}}</style>
<div class="wrap"><h1>WorkHub setup</h1><p><a href="/">← back to WorkHub</a></p>
{f'<p class="setup-banner">{html.escape(msg)}</p>' if msg else ''}
<section class="card"><h2>Gmail · {html.escape(g)}</h2>
<p>Lets WorkHub show the email thread and send your replies from your BSC Gmail.</p>
<p>The client file goes in <code>{folder}</code> as <code>gmail_client.json</code>. Then click Connect and allow access
(read mail + send mail).</p>{connect}</section>
<section class="card" style="margin-top:14px"><h2>Slack · {html.escape(s)}</h2>
<p>Paste your Slack app's <b>User OAuth Token</b> (starts with <code>xoxp-</code>). It is stored only on this laptop.</p>
<form method="post" action="/setup/slack"><input type="hidden" name="t" value="{TOKEN}">
<input type="password" name="slack_token" autocomplete="off" placeholder="xoxp-…">
<p><button class="b" style="border:0">Save Slack token</button></p></form></section></div>"""


def banner():
    missing = [n for n, ok in (("Gmail", gmail_connected()), ("Slack", bool(slack_token()))) if not ok]
    if not missing:
        return ""
    return (f'<section class="card s12 setup-banner">Replying from WorkHub needs {" and ".join(missing)} connected. '
            f'<a href="/setup">Open setup</a></section>')


# ------------------------------------------------------------------ server
class Handler(BaseHTTPRequestHandler):
    server_version = "WorkHub"

    def log_message(self, *a):
        pass

    def _host_ok(self):
        return self.headers.get("Host", "") in ALLOWED_HOSTS

    def _token_ok(self):
        return secrets.compare_digest(self.headers.get("X-WorkHub-Token", ""), TOKEN)

    def _send(self, code, body, ctype="text/html; charset=utf-8", extra=None):
        data = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def _json(self, code, obj):
        self._send(code, json.dumps(obj), "application/json")

    def _redirect(self, to):
        self._send(302, "", extra={"Location": to})

    def _body(self):
        n = int(self.headers.get("Content-Length", 0) or 0)
        return self.rfile.read(min(n, 200_000)).decode("utf-8") if n else ""

    def do_GET(self):
        if not self._host_ok():
            return self._send(403, "forbidden")
        u = urllib.parse.urlparse(self.path)
        q = urllib.parse.parse_qs(u.query)
        try:
            if u.path == "/":
                page = W.render(F.load_state(), F.DATA, F.load_config().get("repo") or W.DEFAULT_REPO, token=TOKEN)
                page = page.replace("<main>", "<main>" + banner(), 1)
                page = page.replace('<div class="meta">', '<div class="meta"><a href="/setup">Setup</a> · ', 1)
                return self._send(200, page)
            if u.path == "/setup":
                return self._send(200, setup_page(q.get("msg", [""])[0]))
            if u.path.startswith("/api/item/"):
                if not self._token_ok():
                    return self._json(403, {"error": "forbidden"})
                return self._json(200, item_detail(u.path.rsplit("/", 1)[1]))
            if u.path == "/oauth/start":
                if q.get("t", [""])[0] != TOKEN:
                    return self._send(403, "forbidden")
                c = gmail_client()
                auth = "https://accounts.google.com/o/oauth2/v2/auth?" + urllib.parse.urlencode({
                    "client_id": c["client_id"], "redirect_uri": REDIRECT, "response_type": "code",
                    "scope": GMAIL_SCOPES, "access_type": "offline", "prompt": "consent", "state": TOKEN})
                return self._redirect(auth)
            if u.path == "/oauth/callback":
                if q.get("state", [""])[0] != TOKEN or "code" not in q:
                    return self._redirect("/setup?msg=" + urllib.parse.quote("Gmail connection was cancelled."))
                c = gmail_client()
                r = http_json("https://oauth2.googleapis.com/token", {
                    "code": q["code"][0], "client_id": c["client_id"], "client_secret": c["client_secret"],
                    "redirect_uri": REDIRECT, "grant_type": "authorization_code"}, form=True)
                if "refresh_token" not in r:
                    return self._redirect("/setup?msg=" + urllib.parse.quote("Google did not return a refresh token; try Connect again."))
                os.makedirs(SECRETS, exist_ok=True)
                with open(GMAIL_TOKEN, "w", encoding="utf-8") as f:
                    json.dump({"refresh_token": r["refresh_token"]}, f)
                _gmail_access["token"] = None
                F.log("gmail connected")
                return self._redirect("/setup?msg=" + urllib.parse.quote(f"Gmail connected ({gmail_me()})."))
            return self._send(404, "not found")
        except Exception as e:
            F.log(f"server GET {u.path} failed: {e!r}")
            if u.path.startswith("/api/"):
                return self._json(500, {"error": str(e)})
            return self._send(500, f"<p>WorkHub error: {html.escape(str(e))}</p>")

    def do_POST(self):
        if not self._host_ok():
            return self._send(403, "forbidden")
        u = urllib.parse.urlparse(self.path)
        try:
            if u.path == "/setup/slack":
                form = urllib.parse.parse_qs(self._body())
                if form.get("t", [""])[0] != TOKEN:
                    return self._send(403, "forbidden")
                tok = form.get("slack_token", [""])[0].strip()
                if not tok.startswith("xoxp-"):
                    return self._redirect("/setup?msg=" + urllib.parse.quote("That is not a user token (it should start with xoxp-)."))
                os.makedirs(SECRETS, exist_ok=True)
                with open(SLACK_TOKEN, "w", encoding="utf-8") as f:
                    f.write(tok)
                try:
                    who = sapi("auth.test")
                    msg = f"Slack connected as {who.get('user')}."
                except Exception as e:
                    msg = f"Token saved, but Slack said: {e}"
                F.log("slack token saved")
                return self._redirect("/setup?msg=" + urllib.parse.quote(msg))
            if not self._token_ok():
                return self._json(403, {"error": "forbidden"})
            body = json.loads(self._body() or "{}")
            iid = body.get("id", "")
            if u.path == "/api/done":
                F.set_status(iid, status="done")
                return self._json(200, {"ok": True})
            if u.path == "/api/snooze":
                F.set_status(iid)
                return self._json(200, {"ok": True})
            if u.path == "/api/reply":
                text = (body.get("text") or "").strip()
                if not text:
                    return self._json(400, {"error": "empty reply"})
                return self._json(200, {"ok": True, "message": send_reply(iid, text, bool(body.get("reply_all")))})
            return self._json(404, {"error": "not found"})
        except Exception as e:
            F.log(f"server POST {u.path} failed: {e!r}")
            return self._json(500, {"error": str(e)})


def running():
    try:
        with socket.create_connection(("127.0.0.1", PORT), timeout=1):
            return True
    except OSError:
        return False


def main():
    if running():
        return
    srv = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    F.log(f"WorkHub app started on http://127.0.0.1:{PORT}")
    srv.serve_forever()


if __name__ == "__main__":
    main()
