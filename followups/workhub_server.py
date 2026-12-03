"""WorkHub app: http://127.0.0.1:8765 — the WorkHub page with working buttons.

Click an item to see its one-line context, then Open (in Gmail / Slack), Done or Snooze.
(Replying from WorkHub was built and then dropped on 2026-12-03: it needed Vaibhav's own Google Cloud and
Slack apps, and he chose not to set those up. Replies are done in Gmail / Slack via Open.)

Safety: binds to 127.0.0.1 only; every action needs the per-install token embedded in the page (a custom
header, so other websites cannot call it), and the Host header must be 127.0.0.1/localhost (DNS rebinding).

Run:  pythonw workhub_server.py      (followups.py check starts it if it is not running)
"""
import json
import os
import secrets
import socket
import sys
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import followups as F  # noqa: E402
import workhub as W  # noqa: E402

PORT = 8765
SECRETS = os.path.join(F.DATA, "secrets")
UI_TOKEN_FILE = os.path.join(SECRETS, "ui_token")
ALLOWED_HOSTS = {f"127.0.0.1:{PORT}", f"localhost:{PORT}"}


def ui_token():
    os.makedirs(SECRETS, exist_ok=True)
    if not os.path.exists(UI_TOKEN_FILE):
        with open(UI_TOKEN_FILE, "w") as f:
            f.write(secrets.token_urlsafe(24))
    with open(UI_TOKEN_FILE) as f:
        return f.read().strip()


TOKEN = ui_token()


def item_detail(iid):
    it = F.load_state()["items"].get(iid)
    if not it:
        raise KeyError("item not found (it may have been closed)")
    cfg = F.load_config()
    d = {"id": it["id"], "source": it["source"], "title": it["title"], "link": it.get("link", ""),
         "context": it.get("context", ""), "snooze_hours": f"{cfg['snooze_hours']:g}", "messages": []}
    if it.get("detail") and it["source"] in ("approval_group", "escalations", "manual"):
        d["note"] = it["detail"]
    return d


class Handler(BaseHTTPRequestHandler):
    server_version = "WorkHub"

    def log_message(self, *a):
        pass

    def _host_ok(self):
        return self.headers.get("Host", "") in ALLOWED_HOSTS

    def _token_ok(self):
        return secrets.compare_digest(self.headers.get("X-WorkHub-Token", ""), TOKEN)

    def _send(self, code, body, ctype="text/html; charset=utf-8"):
        data = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")
        self.end_headers()
        self.wfile.write(data)

    def _json(self, code, obj):
        self._send(code, json.dumps(obj), "application/json")

    def do_GET(self):
        if not self._host_ok():
            return self._send(403, "forbidden")
        path = urllib.parse.urlparse(self.path).path
        try:
            if path == "/":
                page = W.render(F.load_state(), F.DATA, F.load_config().get("repo") or W.DEFAULT_REPO, token=TOKEN)
                return self._send(200, page)
            if path.startswith("/api/item/"):
                if not self._token_ok():
                    return self._json(403, {"error": "forbidden"})
                return self._json(200, item_detail(path.rsplit("/", 1)[1]))
            return self._send(404, "not found")
        except Exception as e:
            F.log(f"server GET {path} failed: {e!r}")
            return self._json(500, {"error": str(e)}) if path.startswith("/api/") else self._send(500, "WorkHub error")

    def do_POST(self):
        if not self._host_ok():
            return self._send(403, "forbidden")
        path = urllib.parse.urlparse(self.path).path
        try:
            if not self._token_ok():
                return self._json(403, {"error": "forbidden"})
            n = int(self.headers.get("Content-Length", 0) or 0)
            body = json.loads(self.rfile.read(min(n, 20_000)).decode("utf-8") or "{}") if n else {}
            iid = body.get("id", "")
            if path == "/api/done":
                F.set_status(iid, status="done")
                return self._json(200, {"ok": True})
            if path == "/api/snooze":
                F.set_status(iid)
                return self._json(200, {"ok": True})
            return self._json(404, {"error": "not found"})
        except Exception as e:
            F.log(f"server POST {path} failed: {e!r}")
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
