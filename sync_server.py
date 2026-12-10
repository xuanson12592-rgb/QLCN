#!/usr/bin/env python3
"""Mini HTTP trigger + import API cho QLCN.

Lang nghe tren 127.0.0.1:8765 — duoc goi tu trinh duyet mo TREN MAY NAY hoac
tu moi thiet bi qua tunnel cong khai (tunnel_keep.sh -> Config!A1 tren sheet).
Co xu ly preflight OPTIONS + header Access-Control-Allow-Private-Network
de trang https (congno.click) goi duoc vao localhost (Chrome Private Network
Access). Chay nen qua cron @reboot.

Endpoints:
  POST /run-sync?who=<user>   -> chay run_daily.sh (bo qua neu dang chay)
  POST /import        {token,type,fileName,importedAt,rows} -> ghi tab PhanCong/NgayTT_T-
  POST /import-clear  {token,type}                          -> xoa tab do
  GET  /sync-status           -> trang thai lan chay + running + log tail
  GET  /healthz               -> kiem tra song
"""

import json
import os
import subprocess
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RUN_SCRIPT = os.path.join(BASE_DIR, "run_daily.sh")
STATUS_FILE = os.path.join(BASE_DIR, "sync_status.json")
LOG_FILE = os.path.join(BASE_DIR, "cron.log")
PORT = 8765
RUNNING_PATTERN = "fetch_report.py|auto_sync.py"
MAX_BODY = 20 * 1024 * 1024

IMPORT_TABS = {
    "assignment": (
        "PhanCong",
        ["Số HĐ", "Nhân viên thu", "Nhân sự DVKH", "Ngày thanh toán T-"],
    ),
    "prevMonth": ("NgayTT_T-", ["Số HĐ", "Ngày thanh toán T-"]),
}
META_TAB = "ImportMeta"


def load_env_file():
    env = {}
    try:
        with open(os.path.join(BASE_DIR, ".env"), encoding="utf-8") as fh:
            for line in fh:
                line = line.strip()
                if line and not line.startswith("#") and "=" in line:
                    key, value = line.split("=", 1)
                    env[key.strip()] = value.strip()
    except Exception:
        pass
    return env


def is_running():
    return (
        subprocess.run(
            ["pgrep", "-f", RUNNING_PATTERN], capture_output=True
        ).returncode
        == 0
    )


def load_status():
    try:
        with open(STATUS_FILE, encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return {}


def log_tail(lines=8):
    try:
        with open(LOG_FILE, encoding="utf-8", errors="replace") as fh:
            return fh.read().splitlines()[-lines:]
    except Exception:
        return []


def sheet_client():
    import gspread

    env = load_env_file()
    sheet_id = env.get("GOOGLE_SHEET_ID", "").strip()
    client = gspread.service_account(
        filename=os.path.join(BASE_DIR, "credentials.json")
    )
    return client.open_by_key(sheet_id)


def get_or_create_ws(ss, name):
    import gspread

    try:
        return ss.worksheet(name)
    except gspread.WorksheetNotFound:
        return ss.add_worksheet(title=name, rows=200, cols=10)


def write_meta(ss, key, value):
    ws = get_or_create_ws(ss, META_TAB)
    try:
        meta = json.loads(ws.acell("A1").value or "{}")
    except Exception:
        meta = {}
    if value:
        meta[key] = value
    else:
        meta.pop(key, None)
    ws.update(values=[[json.dumps(meta, ensure_ascii=False)]], range_name="A1")


def sheet_import(body):
    itype = body.get("type")
    if itype not in IMPORT_TABS:
        raise ValueError("type khong hop le")
    name, headers = IMPORT_TABS[itype]
    rows = body.get("rows") or []
    data = [headers]
    for r in rows:
        cells = r if isinstance(r, list) else [r]
        data.append(["" if c is None else str(c) for c in cells])
    ss = sheet_client()
    ws = get_or_create_ws(ss, name)
    ws.clear()
    ws.update(values=data, range_name="A1")
    write_meta(ss, itype, {
        "fileName": str(body.get("fileName") or ""),
        "importedAt": str(body.get("importedAt") or ""),
        "total": len(rows),
    })
    return {"written": len(rows)}


def sheet_clear(body):
    itype = body.get("type")
    if itype not in IMPORT_TABS:
        raise ValueError("type khong hop le")
    ss = sheet_client()
    get_or_create_ws(ss, IMPORT_TABS[itype][0]).clear()
    write_meta(ss, itype, None)
    return {"cleared": itype}


def start_run(who):
    env = dict(os.environ)
    env["QLCN_TRIGGER"] = f"web:{who}" if who else "web"
    log = open(LOG_FILE, "ab", buffering=0)
    subprocess.Popen(
        ["bash", RUN_SCRIPT],
        cwd=BASE_DIR,
        env=env,
        stdout=log,
        stderr=subprocess.STDOUT,
        start_new_session=True,
    )


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def _cors(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Private-Network", "true")

    def _send(self, code, payload):
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self._cors()
        self.end_headers()
        self.wfile.write(body)

    def do_OPTIONS(self):
        self.send_response(204)
        self._cors()
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "*")
        self.send_header("Access-Control-Max-Age", "600")
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        if path == "/sync-status":
            status = load_status()
            running = is_running()
            state = status.get("state")
            if state == "running" and not running:
                state = "stopped"  # treo giua chung (may tat/mat mang...)
            self._send(200, {
                "ok": True,
                "running": running,
                "state": state,
                "trigger": status.get("trigger"),
                "started_at": status.get("started_at"),
                "finished_at": status.get("finished_at"),
                "message": status.get("message"),
                "log_tail": log_tail(),
            })
            return
        if path == "/healthz":
            self._send(200, {"ok": True})
            return
        self._send(404, {"ok": False, "error": "not found"})

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/run-sync":
            who = urllib.parse.parse_qs(parsed.query).get("who", [""])[0][:40]
            if is_running():
                self._send(200, {"ok": True, "status": "already_running"})
                return
            try:
                start_run(who)
            except Exception as exc:
                self._send(500, {"ok": False, "error": str(exc)})
                return
            self._send(200, {"ok": True, "status": "started"})
            return
        if parsed.path in ("/import", "/import-clear"):
            self._handle_import(parsed.path)
            return
        self._send(404, {"ok": False, "error": "not found"})

    def _handle_import(self, path):
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0 or length > MAX_BODY:
            self._send(413, {"ok": False, "error": "payload rong hoac qua lon"})
            return
        try:
            body = json.loads(self.rfile.read(length))
        except Exception:
            self._send(400, {"ok": False, "error": "body khong phai JSON"})
            return
        token = load_env_file().get("SHEET_API_TOKEN", "")
        if not token or body.get("token") != token:
            self._send(403, {"ok": False, "error": "sai token"})
            return
        try:
            result = sheet_import(body) if path == "/import" else sheet_clear(body)
        except Exception as exc:
            self._send(500, {"ok": False, "error": str(exc)})
            return
        self._send(200, {"ok": True, **result})

    def log_message(self, fmt, *args):
        return


if __name__ == "__main__":
    server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    print(f"sync_server dang lang nghe http://127.0.0.1:{PORT}", flush=True)
    server.serve_forever()
