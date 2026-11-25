"""Jarvis dashboard: read-only page at http://localhost:8765, built live from the Excel files.

Run: python %USERPROFILE%\\Jarvis\\tools\\dashboard.py   (start-jarvis.ps1 starts it hidden)
Binds to 127.0.0.1 only: it shows wages and payments, so it must not be reachable from the network.
"""
import html
import os
import sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import jarvis_xl  # noqa: E402

PORT = int(os.environ.get("JARVIS_DASHBOARD_PORT", "8765"))
STYLE = """
:root{--bg:#f6f7f9;--card:#fff;--fg:#1d2330;--muted:#6b7280;--line:#e5e7eb;--red:#c0392b;--amber:#b7791f;--green:#2f855a}
@media (prefers-color-scheme: dark){:root{--bg:#14171c;--card:#1d2129;--fg:#e8eaee;--muted:#9aa3af;--line:#2d3340;--red:#ef6b5b;--amber:#e0a53a;--green:#5cc28a}}
body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.45 system-ui,Segoe UI,sans-serif}
main{max-width:980px;margin:0 auto;padding:20px 16px}
h1{font-size:22px;margin:0 0 4px}h2{font-size:16px;margin:0 0 10px}
.sub{color:var(--muted);margin-bottom:18px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px;margin-bottom:14px;overflow-x:auto}
table{border-collapse:collapse;width:100%}td,th{text-align:left;padding:6px 8px;border-bottom:1px solid var(--line);vertical-align:top}
th{color:var(--muted);font-weight:600;font-size:13px}td.num{text-align:right;font-variant-numeric:tabular-nums}
.over{color:var(--red);font-weight:600}.soon{color:var(--amber);font-weight:600}.ok{color:var(--green)}.muted{color:var(--muted)}
"""


def e(v):
    return html.escape("" if v is None else str(v))


def money(amount, currency):
    return "" if amount is None else f"{amount:,} {e(currency)}" if isinstance(amount, (int, float)) else e(amount)


def when(days_left):
    if days_left < 0:
        return f'<span class="over">{-days_left} day(s) overdue</span>'
    if days_left == 0:
        return '<span class="over">today</span>'
    if days_left == 1:
        return '<span class="soon">tomorrow</span>'
    return f"in {days_left} days"


def page():
    try:
        d = jarvis_xl.today_data(days=30)
    except SystemExit:  # jarvis_xl.die() on a missing workbook
        return "<p>Could not read the Excel files.</p>"
    except Exception as ex:  # e.g. file mid-save; show it, don't crash the server
        return f"<p>Could not read the Excel files: {e(ex)}</p>"
    due_rows = "".join(
        f"<tr><td>{when(x['days_left'])}</td><td>{e(x['due'])}</td><td>{e(x['what'])}</td>"
        f"<td>{e(x['sheet'])}</td><td>{e(x['site'])}</td><td class='num'>{money(x['amount'], x['currency'])}</td></tr>"
        for x in d["due"]) or '<tr><td colspan="6" class="muted">Nothing due in the next 30 days.</td></tr>'
    site_rows = "".join(
        f"<tr><td>{e(s['site'])}</td><td>{len(s['crew'])}</td>"
        f"<td>{e(', '.join(s['on_site_today'])) if s['attendance_logged'] else '<span class=soon>not logged yet</span>'}</td>"
        f"<td class='num'>{'<br>'.join(money(v, k) for k, v in s['expenses_this_month'].items()) or '-'}</td></tr>"
        for s in d["sites"]) or '<tr><td colspan="4" class="muted">No active sites.</td></tr>'
    return f"""
<h1>Jarvis</h1><div class="sub">{e(d['weekday'])} {e(d['date'])} · read live from Excel · refreshes every minute</div>
<div class="card"><h2>Due (next 30 days)</h2><table>
<tr><th>When</th><th>Date</th><th>What</th><th>Sheet</th><th>Site</th><th>Amount</th></tr>{due_rows}</table></div>
<div class="card"><h2>Active sites</h2><table>
<tr><th>Site</th><th>Crew</th><th>On site today</th><th>Expenses this month</th></tr>{site_rows}</table></div>"""


class Handler(BaseHTTPRequestHandler):
    def do_GET(self):
        if self.path not in ("/", "/index.html"):
            self.send_error(404)
            return
        body = (f'<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Jarvis dashboard</title>'
                f'<meta name="viewport" content="width=device-width,initial-scale=1"><meta http-equiv="refresh" content="60">'
                f"<style>{STYLE}</style></head><body><main>{page()}</main></body></html>").encode()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *_):  # quiet
        pass


if __name__ == "__main__":
    try:
        ThreadingHTTPServer(("127.0.0.1", PORT), Handler).serve_forever()
    except OSError:
        sys.exit(0)  # port already taken: a dashboard is already running
