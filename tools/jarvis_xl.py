"""Jarvis Excel tool: the only way Jarvis writes or totals site/company numbers.

All totals are computed here by code (never by the model), split per currency.
Usage (run with: python %USERPROFILE%\\Jarvis\\tools\\jarvis_xl.py ...):
  init                                   create Jarvis-Data folders + 00 Company\\Company.xlsx; adds sheets/columns
                                         that newer versions need to existing workbooks (never removes anything)
  new-site "Site name"                   create 01 Sites\\<Site> (00 Design\\DWG|PDF, 01 Contract ... 11 Photos) + Register.xlsx
  archive "Site name"                    job finished: move 01 Sites\\<Site> to 02 Archive\\<Site>
  add FILE SHEET '{"Col": value, ...}'   append one row, prints the row number
  update FILE SHEET ROW '{"Col": v}' --why "reason"   change cells + write Change log
  show FILE SHEET [--where Col=val ...] [--month YYYY-MM] [--from DATE] [--to DATE]   rows as JSON
  sum  FILE SHEET COLUMN [same filters]  totals per currency (--from/--to are inclusive, on the row's first date)
  today [--date YYYY-MM-DD] [--days 7]   open items due (remind=true: due tomorrow/today/overdue)
                                         + per active site: crew, who's on site today, month expenses
  attendance-sheet --month YYYY-MM       copy all sites' hours into Ace's Kohe_Shenues month sheet
                                         (00 Company\\Attendance\\Kohe_Shenues_YYYY.xlsx)
  report --month YYYY-MM [--site S]      money per active site and currency: billed (net of VAT), received,
                                         still owed, costs (wages, expenses, subcontractors, paid site bills),
                                         gross profit; for the month and to date
  tax-calendar --month YYYY-MM           add that month's tax deadlines from knowledge\\tax-deadlines.json to
                                         company Taxes (only missing ones; amounts stay empty for Ace/accountant)
  file SRC DEST                         move a Telegram download into Jarvis-Data (DEST relative to
                                         Jarvis-Data or absolute inside it); never overwrites
  selftest                               run the built-in check
FILE is a path, or "company", or "site:<Site name>".
"""
import argparse
import datetime as dt
import json
import os
import re
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

HERE = Path(__file__).resolve().parents[1]
ROOT = Path(os.environ.get("JARVIS_DATA_DIR", Path.home() / "Jarvis-Data"))

COMPANY_SHEETS = {
    "Taxes": ["Period", "Type", "Amount", "Currency", "Due", "Paid date", "Receipt"],
    "Bills": ["Supplier", "Site", "Invoice no", "Amount", "Currency", "Due", "Status", "Paid date", "Receipt"],
    # one row per situation sent to an investor; Amount = total with VAT, VAT = the VAT part of it
    "Owed to me": ["Investor", "Site", "Doc no", "Amount", "Currency", "Issued", "Due", "Received", "Received date",
                   "VAT"],
    "Payments in": ["Date", "Investor", "Site", "Amount", "Currency", "For doc", "Receipt"],
    "Reminders": ["What", "Due", "Status", "Last reminded", "Calendar event"],
    "Change log": ["Date", "Sheet", "Row", "Old", "New", "Why"],
}
SITE_SHEETS = {
    "Setup": ["Field", "Value"],
    "Crew": ["Worker", "Role", "Day rate", "Currency", "Type", "Active from", "Active to"],
    "Attendance": ["Date", "Worker", "Noon", "Evening", "Hours", "Note"],
    "Advances": ["Date", "Worker", "Amount", "Currency", "Note"],
    "Wages": ["Month", "Worker", "Days", "Hours", "Day rate", "Currency", "Gross", "Advances", "To pay", "Paid date", "Receipt"],
    "Expenses": ["Date", "Supplier", "Item", "Qty", "Amount", "Currency", "Category", "Receipt"],
    "Rentals": ["Item", "Supplier", "Start", "Rate", "Rate unit", "Currency", "End", "Note"],
    "Materials": ["Ordered", "Supplier", "Item", "Qty", "Needed by", "Delivered", "Delivery note", "Bill no"],
    "Subcontractors": ["Name", "Work", "Agreed amount", "Currency", "Note"],
    "Sub payments": ["Date", "Name", "Amount", "Currency", "Receipt"],
    "Change log": ["Date", "Sheet", "Row", "Old", "New", "Why"],
}
SETUP_FIELDS = ["Site", "Investor", "Contract value", "Currency", "Start date", "Invoicing rule", "Templates"]
# Jarvis's own structure (Ace chose it, 2026-11-17). Active jobs in 01 Sites, finished ones in 02 Archive.
COMPANY, SITES, ARCHIVE = "00 Company", "01 Sites", "02 Archive"
COMPANY_DIRS = ["Attendance", "Taxes", "Bills", "Accountant"]
SITE_DIRS = ["00 Design/DWG", "00 Design/PDF", "01 Contract", "02 Diary", "03 Wages", "04 Expenses", "05 Rentals", "06 Materials",
             "07 Subcontractors", "08 Measurements", "09 Situations", "10 Invoices", "11 Photos"]
TAX_DEADLINES = HERE / "knowledge" / "tax-deadlines.json"
# Formula columns shown in Excel for the user; the script never trusts them for totals.
FORMULAS = {("Wages", "Gross"): "=IFERROR(D{r}/8*E{r},\"\")", ("Wages", "To pay"): "=IFERROR(G{r}-H{r},\"\")"}
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def die(msg):
    print(json.dumps({"ok": False, "error": msg}, ensure_ascii=False))
    sys.exit(1)


def registers(archived=True):
    """Site registers: active ones in 01 Sites, then (unless archived=False) finished ones in 02 Archive."""
    active = sorted((ROOT / SITES).glob("*/Register.xlsx"))
    return active + sorted((ROOT / ARCHIVE).glob("*/Register.xlsx")) if archived else active


def resolve(file):
    if file == "company":
        return ROOT / COMPANY / "Company.xlsx"
    if file.startswith("site:"):
        hit = [r for r in registers() if r.parent.name.lower() == file[5:].lower()]
        if not hit:
            die(f"No site '{file[5:]}'. Sites: {[r.parent.name for r in registers()]}")
        return hit[0]
    return Path(file)


def new_book(path, sheets):
    wb = Workbook()
    wb.remove(wb.active)
    for name, cols in sheets.items():
        ws = wb.create_sheet(name)
        ws.append(cols)
        for c in ws[1]:
            c.font = Font(bold=True)
        ws.freeze_panes = "A2"
    save(wb, path)


def save(wb, path):
    try:
        wb.save(path)
    except PermissionError:
        die(f"{path.name} is open in Excel. Close it and I'll try again.")


def open_sheet(path, sheet):
    if not path.exists():
        die(f"No workbook at {path}")
    wb = load_workbook(path)
    if sheet not in wb.sheetnames:
        die(f"No sheet '{sheet}' in {path.name}. Sheets: {wb.sheetnames}")
    ws = wb[sheet]
    return wb, ws, [c.value for c in ws[1]]


def to_cell(v):
    if isinstance(v, str) and DATE_RE.match(v):
        return dt.date.fromisoformat(v)
    return v


def from_cell(v):
    return v.date().isoformat() if isinstance(v, dt.datetime) else v.isoformat() if isinstance(v, dt.date) else v


def rows(ws, headers):
    for i, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if any(v is not None for v in r):
            yield i, {h: from_cell(v) for h, v in zip(headers, r)}


def matches(row, where, month, since=None, until=None):
    for cond in where or []:
        k, _, v = cond.partition("=")
        if str(row.get(k, "")).strip().lower() != v.strip().lower():
            return False
    first_date = next((v for v in row.values() if isinstance(v, str) and DATE_RE.match(v)), None)
    if (since or until) and (not first_date or (since and first_date < since) or (until and first_date > until)):
        return False
    if month:
        month_val = row.get("Month") or row.get("Period") or first_date or ""
        if not str(month_val).startswith(month):
            return False
    return True


def ensure_sheets(path, sheets):
    """Add sheets/columns a newer tool version knows about to an existing workbook. Never removes anything."""
    wb, added = load_workbook(path), []
    for name, cols in sheets.items():
        if name not in wb.sheetnames:
            ws = wb.create_sheet(name)
            ws.append(cols)
            for c in ws[1]:
                c.font = Font(bold=True)
            ws.freeze_panes = "A2"
            added.append(name)
            continue
        ws = wb[name]
        have = [c.value for c in ws[1]]
        for col in cols:
            if col not in have:
                have.append(col)
                ws.cell(1, len(have), col).font = Font(bold=True)
                added.append(f"{name}.{col}")
    if added:
        save(wb, path)
    return added


def cmd_init(_):
    for d in COMPANY_DIRS:
        (ROOT / COMPANY / d).mkdir(parents=True, exist_ok=True)
    for d in [SITES, ARCHIVE, "99 Inbox"]:
        (ROOT / d).mkdir(parents=True, exist_ok=True)
    p = resolve("company")
    upgraded = {}
    if p.exists():
        upgraded[p.name] = ensure_sheets(p, COMPANY_SHEETS)
    else:
        new_book(p, COMPANY_SHEETS)
    for reg in registers():
        upgraded[reg.parent.name] = ensure_sheets(reg, SITE_SHEETS)
        for d in SITE_DIRS:  # folders added in newer versions
            (reg.parent / d).mkdir(parents=True, exist_ok=True)
    print(json.dumps({"ok": True, "root": str(ROOT), "company": str(p),
                      "upgraded": {k: v for k, v in upgraded.items() if v}}, ensure_ascii=False))


def cmd_new_site(a):
    if any(r.parent.name.lower() == a.name.lower() for r in registers()):
        die(f"Site '{a.name}' already exists")
    site = ROOT / SITES / a.name
    for d in SITE_DIRS:
        (site / d).mkdir(parents=True, exist_ok=True)
    new_book(site / "Register.xlsx", SITE_SHEETS)
    wb, ws, _ = open_sheet(site / "Register.xlsx", "Setup")
    for f in SETUP_FIELDS:
        ws.append([f, a.name if f == "Site" else None])
    save(wb, site / "Register.xlsx")
    print(json.dumps({"ok": True, "site": str(site)}))


def cmd_archive(a):
    hit = [r.parent for r in registers(archived=False) if r.parent.name.lower() == a.name.lower()]
    if not hit:
        die(f"No active site '{a.name}'. Active: {[r.parent.name for r in registers(archived=False)]}")
    dest = ROOT / ARCHIVE / hit[0].name
    if dest.exists():
        die(f"{dest} already exists")
    dest.parent.mkdir(parents=True, exist_ok=True)
    try:
        hit[0].rename(dest)
    except PermissionError:
        die("A file of this site is open (Excel?). Close it and I'll try again.")
    print(json.dumps({"ok": True, "archived": str(dest)}, ensure_ascii=False))


def cmd_add(a):
    path = resolve(a.file)
    wb, ws, headers = open_sheet(path, a.sheet)
    data = json.loads(a.data)
    unknown = set(data) - set(headers)
    if unknown:
        die(f"Unknown columns {sorted(unknown)}. Columns: {headers}")
    r = ws.max_row + 1
    for col, h in enumerate(headers, start=1):
        f = FORMULAS.get((a.sheet, h))
        ws.cell(r, col, f.format(r=r) if f and h not in data else to_cell(data.get(h)))
    save(wb, path)
    print(json.dumps({"ok": True, "file": str(path), "sheet": a.sheet, "row": r}))


def cmd_update(a):
    path = resolve(a.file)
    wb, ws, headers = open_sheet(path, a.sheet)
    data = json.loads(a.data)
    unknown = set(data) - set(headers)
    if unknown:
        die(f"Unknown columns {sorted(unknown)}")
    if not 2 <= a.row <= ws.max_row:
        die(f"Row {a.row} doesn't exist")
    old = {h: from_cell(ws.cell(a.row, headers.index(h) + 1).value) for h in data}
    for h, v in data.items():
        ws.cell(a.row, headers.index(h) + 1, to_cell(v))
    if "Change log" in wb.sheetnames:
        wb["Change log"].append([dt.date.today(), a.sheet, a.row,
                                 json.dumps(old, ensure_ascii=False, default=str),
                                 json.dumps(data, ensure_ascii=False), a.why])
    save(wb, path)
    print(json.dumps({"ok": True, "row": a.row, "old": old, "new": data}, ensure_ascii=False, default=str))


def cmd_show(a):
    _, ws, headers = open_sheet(resolve(a.file), a.sheet)
    out = [dict(row=i, **r) for i, r in rows(ws, headers) if matches(r, a.where, a.month, a.since, a.until)]
    print(json.dumps({"ok": True, "count": len(out), "rows": out}, ensure_ascii=False, default=str))


def totals(numbered_rows, column):
    """Sum one column per currency. Returns (totals, used_rows, skipped_formula_rows)."""
    out, used, skipped = {}, [], []
    for i, r in numbered_rows:
        v = r.get(column)
        if isinstance(v, str) and v.startswith("="):
            skipped.append(i)  # formula cell: no trusted value
            continue
        if not isinstance(v, (int, float)):
            continue
        cur = r.get("Currency") or "?"  # never mix currencies
        out[cur] = round(out.get(cur, 0) + v, 2)
        used.append(i)
    return out, used, skipped


def cmd_sum(a):
    _, ws, headers = open_sheet(resolve(a.file), a.sheet)
    if a.column not in headers:
        die(f"No column '{a.column}'. Columns: {headers}")
    t, used, skipped = totals(((i, r) for i, r in rows(ws, headers)
                               if matches(r, a.where, a.month, a.since, a.until)), a.column)
    print(json.dumps({"ok": True, "sheet": a.sheet, "column": a.column, "totals": t,
                      "rows": used, "skipped_formula_rows": skipped}))


# Open items Ace has to act on: sheet -> (label column, "still open?" test)
DUE_SHEETS = {
    "Reminders": ("What", lambda r: str(r.get("Status") or "open").lower() == "open"),
    "Bills": ("Supplier", lambda r: not r.get("Paid date") and "paid" not in str(r.get("Status") or "").lower()),
    "Taxes": ("Type", lambda r: not r.get("Paid date")),
    "Owed to me": ("Investor", lambda r: not r.get("Received date")),
}


def sheet_rows(wb, name):
    ws = wb[name]
    return list(rows(ws, [c.value for c in ws[1]]))


def today_data(day=None, days=7):
    """Everything the brief, the 12/13/18 checks and the dashboard need, computed by code."""
    day = day or dt.date.today()
    wb = load_workbook(resolve("company"))
    due = []
    for sheet, (label, still_open) in DUE_SHEETS.items():
        for i, r in sheet_rows(wb, sheet):
            d = r.get("Due")
            if not (isinstance(d, str) and DATE_RE.match(d)) or not still_open(r):
                continue
            left = (dt.date.fromisoformat(d) - day).days
            if left <= days:
                due.append({"sheet": sheet, "row": i, "what": r.get(label), "site": r.get("Site"), "due": d,
                            "days_left": left, "remind": left <= 1,  # day before, due day, daily after
                            "amount": r.get("Amount"), "currency": r.get("Currency"),
                            "calendar_event": r.get("Calendar event")})
    due.sort(key=lambda x: x["days_left"])
    sites, iso, month = [], day.isoformat(), day.isoformat()[:7]
    for reg in registers(archived=False):
        swb = load_workbook(reg)
        crew = [r for _, r in sheet_rows(swb, "Crew") if not r.get("Active to") or str(r["Active to"]) >= iso]
        att = [r for _, r in sheet_rows(swb, "Attendance") if r.get("Date") == iso]
        exp = [(i, r) for i, r in sheet_rows(swb, "Expenses") if str(r.get("Date") or "").startswith(month)]
        sites.append({"site": reg.parent.name, "crew": [r["Worker"] for r in crew],
                      "on_site_today": [r["Worker"] for r in att], "attendance_logged": bool(att),
                      "expenses_this_month": totals(exp, "Amount")[0]})
    return {"ok": True, "date": iso, "weekday": day.strftime("%A"), "due": due, "sites": sites}


INBOX = Path(os.environ.get("JARVIS_TELEGRAM_INBOX", HERE / ".claude-config" / "channels" / "telegram" / "inbox"))


def cmd_file(a):
    """Move a Telegram download into Jarvis-Data. Only inbox -> Jarvis-Data; never overwrites."""
    src, dest = Path(a.src).resolve(), Path(a.dest)
    dest = (dest if dest.is_absolute() else ROOT / dest).resolve()
    if INBOX.resolve() not in src.parents or not src.is_file():
        die(f"Source must be a file in the Telegram inbox ({INBOX})")
    if ROOT.resolve() not in dest.parents:
        die(f"Destination must be inside {ROOT}")
    dest.parent.mkdir(parents=True, exist_ok=True)
    final, n = dest, 2
    while final.exists():  # keep both: name_2.ext, name_3.ext
        final = dest.with_name(f"{dest.stem}_{n}{dest.suffix}")
        n += 1
    src.replace(final)
    print(json.dumps({"ok": True, "filed": str(final)}, ensure_ascii=False))


MONTHS_SQ = ["Janar", "Shkurt", "Mars", "Prill", "Maj", "Qershor", "Korrik", "Gusht", "Shtator", "Tetor", "Nëntor", "Dhjetor"]


# Ace's own attendance file: the ONLY file in the owner's work folder Jarvis may write (Ace, 2026-11-17), only via attendance-sheet.
ACE_ATTENDANCE = Path(os.environ.get("JARVIS_OWNER_ATTENDANCE_DIR", HERE / "owner-attendance"))


def fill_attendance(path, y, m, month, hours, sites, backup_dir=None):
    """Write worker-hour cells (and an empty note cell with the site) into one Kohe_Shenues workbook.
    His formulas stay untouched. backup_dir: copy the file there first (once a day) before changing it."""
    wb = load_workbook(path)
    name = f"{MONTHS_SQ[m - 1]} {y}"
    if name not in wb.sheetnames:
        return {"file": str(path), "ok": False, "error": f"No sheet '{name}': Ace adds the month first"}
    ws = wb[name]
    cols, total_col = {}, None
    for c in range(3, ws.max_column + 1):
        v = ws.cell(1, c).value
        if isinstance(v, str) and "TOTAL" in v.upper():
            total_col = c
            break
        if isinstance(v, str) and v.strip():
            cols[v.strip().lower()] = c
    rows_by_date = {}
    for r in range(2, ws.max_row + 1):
        v, iso = ws.cell(r, 1).value, None
        if isinstance(v, (dt.datetime, dt.date)):
            iso = from_cell(v)
        elif isinstance(v, str):
            try:
                iso = dt.datetime.strptime(v.strip(), "%d.%m.%Y").date().isoformat()
            except ValueError:
                pass
        if iso and iso.startswith(month):
            rows_by_date[iso] = r
    written = 0
    for (d, w), h in hours.items():
        if w in cols and d in rows_by_date and ws.cell(rows_by_date[d], cols[w]).value != h:
            ws.cell(rows_by_date[d], cols[w], h)
            written += 1
    if total_col:
        for d, ss in sites.items():
            note = ws.cell(rows_by_date[d], total_col + 1) if d in rows_by_date else None
            if note is not None and note.value in (None, ""):  # never overwrite Ace's own notes
                note.value = ", ".join(sorted(ss))
                written += 1
    if written:
        if backup_dir:
            backup_dir.mkdir(parents=True, exist_ok=True)
            bk = backup_dir / f"{dt.date.today().isoformat()}_{path.name}"
            if not bk.exists():
                bk.write_bytes(path.read_bytes())
        try:
            wb.save(path)
        except PermissionError:
            return {"file": str(path), "ok": False, "error": f"{path.name} is open in Excel: close it and I'll retry"}
    return {"file": str(path), "ok": True, "sheet": name, "cells_written": written,
            "workers_not_in_sheet": sorted({w for _, w in hours if w not in cols})}


def cmd_attendance_sheet(a):
    """Copy the month's hours from every site register into Jarvis's Kohe_Shenues copy AND Ace's original."""
    y, m = map(int, a.month.split("-"))
    path = ROOT / COMPANY / "Attendance" / f"Kohe_Shenues_{y}.xlsx"
    if not path.exists():
        die(f"No attendance workbook {path.name}")
    hours, sites = {}, {}
    for reg in registers():
        for _, r in sheet_rows(load_workbook(reg), "Attendance"):
            d = r.get("Date")
            if not (isinstance(d, str) and d.startswith(a.month)) or not r.get("Worker"):
                continue
            key = (d, str(r["Worker"]).strip().lower())
            hours[key] = hours.get(key, 0) + (8 if r.get("Hours") is None else r["Hours"])
            sites.setdefault(d, set()).add(reg.parent.name)
    out = [fill_attendance(path, y, m, a.month, hours, sites)]
    ace = ACE_ATTENDANCE / path.name
    if ace.exists():
        out.append(fill_attendance(ace, y, m, a.month, hours, sites, ROOT / COMPANY / "Attendance" / "backup"))
    else:
        out.append({"file": str(ace), "ok": False, "error": "Ace's attendance file not found"})
    print(json.dumps({"ok": all(o["ok"] for o in out), "files": out}, ensure_ascii=False))


def cmd_today(a):
    print(json.dumps(today_data(dt.date.fromisoformat(a.date) if a.date else None, a.days),
                     ensure_ascii=False, default=str))


def report_data(month, site=None):
    """Money per site and currency, all by code. 'month' = that month only, 'to_date' = everything up to its end.
    Billed comes from company 'Owed to me' (situations), received from 'Payments in', costs from the site register
    (Wages = Hours/8 x Day rate, Expenses, Sub payments) plus company Bills paid for that site."""
    cwb = load_workbook(resolve("company"))
    regs = [resolve("site:" + site)] if site else registers(archived=False)
    out, warnings = [], []
    for reg in regs:
        name, swb, money = reg.parent.name, load_workbook(reg), {}

        def put(key, when, v, cur):
            if not isinstance(v, (int, float)) or isinstance(v, bool) or not when or str(when)[:7] > month:
                return
            m = money.setdefault(cur or "?", {})
            for bucket in ("to_date", "month") if str(when)[:7] == month else ("to_date",):
                b = m.setdefault(bucket, {})
                b[key] = round(b.get(key, 0) + v, 2)

        def same_site(r):
            return str(r.get("Site") or "").strip().lower() == name.lower()

        for i, r in sheet_rows(cwb, "Owed to me"):
            if same_site(r):
                put("billed", r.get("Issued"), r.get("Amount"), r.get("Currency"))
                put("vat", r.get("Issued"), r.get("VAT"), r.get("Currency"))
                if isinstance(r.get("Amount"), (int, float)) and r.get("VAT") is None:
                    warnings.append(f"{name}: Owed to me row {i} has no VAT, net billed counts it as 0 VAT")
        for _, r in sheet_rows(cwb, "Payments in"):
            if same_site(r):
                put("received", r.get("Date"), r.get("Amount"), r.get("Currency"))
        for _, r in sheet_rows(cwb, "Bills"):
            if same_site(r) and r.get("Paid date"):
                put("bills", r.get("Paid date"), r.get("Amount"), r.get("Currency"))
        for _, r in sheet_rows(swb, "Expenses"):
            put("expenses", r.get("Date"), r.get("Amount"), r.get("Currency"))
        for _, r in sheet_rows(swb, "Sub payments"):
            put("subcontractors", r.get("Date"), r.get("Amount"), r.get("Currency"))
        for i, r in sheet_rows(swb, "Wages"):
            h, rate = r.get("Hours"), r.get("Day rate")
            if isinstance(h, (int, float)) and isinstance(rate, (int, float)):
                put("wages", r.get("Month"), h / 8 * rate, r.get("Currency"))
            else:
                warnings.append(f"{name}: Wages row {i} has no Hours or Day rate, not counted")
        for cur, m in money.items():
            for b in m.values():
                b["billed_net"] = round(b.get("billed", 0) - b.get("vat", 0), 2)
                b["costs"] = round(sum(b.get(k, 0) for k in ("wages", "expenses", "subcontractors", "bills")), 2)
                b["gross_profit"] = round(b["billed_net"] - b["costs"], 2)
            td = m.get("to_date", {})
            td["still_owed"] = round(td.get("billed", 0) - td.get("received", 0), 2)
        out.append({"site": name, "money": money})
    return {"ok": True, "month": month, "sites": out, "warnings": warnings,
            "note": "norm (per m2) workers count only once their payments are logged as Sub payments or Wages"}


def cmd_report(a):
    print(json.dumps(report_data(a.month, a.site), ensure_ascii=False, default=str))


def cmd_tax_calendar(a):
    """Add this month's tax deadlines (knowledge\\tax-deadlines.json) to company Taxes, once each."""
    cfg = json.loads(TAX_DEADLINES.read_text(encoding="utf-8"))
    y, m = map(int, a.month.split("-"))
    today = dt.date.fromisoformat(a.today) if a.today else dt.date.today()
    path = resolve("company")
    wb, ws, headers = open_sheet(path, "Taxes")
    have = {(str(r.get("Type")), str(r.get("Period"))) for _, r in rows(ws, headers)}
    added = []
    for d in cfg["deadlines"]:
        if d["months"] != "all" and m not in d["months"]:
            continue
        last = (dt.date(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1)).day
        due = dt.date(y, m, min(d["day"], last))
        while due.weekday() >= 5:  # ponytail: weekend -> Monday; public holidays not handled, accountant confirms
            due += dt.timedelta(days=1)
        prev = dt.date(y, m, 1) - dt.timedelta(days=1)
        period = {"previous_month": prev.strftime("%Y-%m"), "previous_year": str(y - 1),
                  "this_month": f"{y}-{m:02d}"}[d["period"]]
        if (d["type"], period) in have or due < today:  # a deadline already passed is history, not a reminder
            continue
        row = {"Period": period, "Type": d["type"], "Currency": "ALL", "Due": due}
        ws.append([row.get(h) for h in headers])
        added.append({"type": d["type"], "period": period, "due": due.isoformat(), "source": d.get("source")})
    if added:
        save(wb, path)
    print(json.dumps({"ok": True, "added": added, "confirmed_by_accountant": cfg.get("confirmed_by_accountant", False)},
                     ensure_ascii=False))


def cmd_selftest(_):
    global ROOT
    import contextlib
    import io
    with tempfile.TemporaryDirectory() as tmp:
        ROOT = Path(tmp)

        def run(*argv):
            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                main(list(argv))
            return json.loads(buf.getvalue())

        run("init")
        run("new-site", "Test Site")
        run("add", "site:Test Site", "Expenses", '{"Date":"2026-11-13","Item":"cement","Amount":25000,"Currency":"ALL"}')
        run("add", "site:Test Site", "Expenses", '{"Date":"2026-11-14","Item":"pump","Amount":300,"Currency":"EUR"}')
        run("add", "site:Test Site", "Expenses", '{"Date":"2026-10-30","Item":"sand","Amount":5000,"Currency":"ALL"}')
        s = run("sum", "site:Test Site", "Expenses", "Amount", "--month", "2026-11")
        assert s["totals"] == {"ALL": 25000, "EUR": 300}, s
        r = run("sum", "site:Test Site", "Expenses", "Amount", "--from", "2026-10-30", "--to", "2026-11-13")
        assert r["totals"] == {"ALL": 30000}, r
        run("add", "site:Test Site", "Wages", '{"Month":"2026-11","Worker":"A","Hours":80,"Day rate":3000,"Advances":5000,"Currency":"ALL"}')
        w = run("sum", "site:Test Site", "Wages", "Gross")
        assert w["totals"] == {} and w["skipped_formula_rows"] == [2], w
        u = run("update", "site:Test Site", "Expenses", "2", '{"Amount":26000}', "--why", "receipt misread")
        assert u["old"] == {"Amount": 25000}, u
        log = run("show", "site:Test Site", "Change log")
        assert log["count"] == 1 and log["rows"][0]["Why"] == "receipt misread", log
        t = run("add", "company", "Taxes", '{"Period":"2026-10","Type":"contributions","Amount":1000,"Currency":"ALL"}')
        assert t["row"] == 2, t
        run("add", "company", "Bills", '{"Supplier":"X","Amount":85000,"Currency":"ALL","Due":"2026-11-14"}')
        run("add", "company", "Bills", '{"Supplier":"Y","Amount":10,"Currency":"EUR","Due":"2026-11-10","Paid date":"2026-11-09"}')
        run("add", "site:Test Site", "Crew", '{"Worker":"A","Day rate":3000,"Currency":"ALL"}')
        run("add", "site:Test Site", "Attendance", '{"Date":"2026-11-13","Worker":"A","Hours":8}')
        d = today_data(dt.date(2026, 11, 13))
        assert [(x["what"], x["days_left"], x["remind"]) for x in d["due"]] == [("X", 1, True)], d["due"]
        s0 = d["sites"][0]
        assert s0["on_site_today"] == ["A"] and s0["expenses_this_month"] == {"ALL": 26000, "EUR": 300}, s0
        assert today_data(dt.date(2026, 11, 14))["sites"][0]["attendance_logged"] is False
        assert (ROOT / SITES / "Test Site" / "05 Rentals").is_dir() and (ROOT / SITES / "Test Site" / "00 Design" / "DWG").is_dir()
        run("new-site", "Old Job")
        run("archive", "old job")
        assert (ROOT / ARCHIVE / "Old Job" / "Register.xlsx").is_file()
        assert [x["site"] for x in today_data(dt.date(2026, 11, 13))["sites"]] == ["Test Site"]  # archived hidden
        assert resolve("site:Old Job").parent.parent.name == ARCHIVE  # still reachable
        # report: billed 120 (VAT 20) in Nov, paid 50; costs: wages 2 days x 3000, expenses 26000 ALL in Nov
        run("add", "company", "Owed to me", '{"Site":"Test Site","Amount":120000,"VAT":20000,"Currency":"ALL","Issued":"2026-11-05"}')
        run("add", "company", "Payments in", '{"Date":"2026-11-20","Site":"Test Site","Amount":50000,"Currency":"ALL"}')
        run("add", "company", "Bills", '{"Supplier":"Z","Site":"Test Site","Amount":1000,"Currency":"ALL","Due":"2026-11-02","Paid date":"2026-11-02"}')
        run("add", "site:Test Site", "Wages", '{"Month":"2026-10","Worker":"B","Hours":16,"Day rate":3000,"Currency":"ALL"}')
        rp = report_data("2026-11")["sites"][0]["money"]["ALL"]
        assert rp["month"] == {"billed": 120000, "vat": 20000, "received": 50000, "bills": 1000, "expenses": 26000,
                               "wages": 30000, "billed_net": 100000, "costs": 57000, "gross_profit": 43000}, rp
        assert rp["to_date"]["wages"] == 36000 and rp["to_date"]["expenses"] == 31000 and rp["to_date"]["still_owed"] == 70000, rp
        assert report_data("2026-10")["sites"][0]["money"]["ALL"]["to_date"].get("billed", 0) == 0
        global TAX_DEADLINES
        TAX_DEADLINES = Path(tmp) / "tax.json"
        TAX_DEADLINES.write_text(json.dumps({"deadlines": [
            {"type": "VAT", "day": 14, "months": "all", "period": "previous_month"},
            {"type": "Profit tax", "day": 31, "months": [3], "period": "previous_year"}]}))
        assert run("tax-calendar", "--month", "2026-11", "--today", "2026-11-17")["added"] == []  # 16th passed
        tc = run("tax-calendar", "--month", "2026-11", "--today", "2026-11-01")
        assert tc["added"] == [{"type": "VAT", "period": "2026-10", "due": "2026-11-16", "source": None}], tc  # 14th = Sat
        assert run("tax-calendar", "--month", "2026-11", "--today", "2026-11-01")["added"] == []  # never twice
        assert run("tax-calendar", "--month", "2027-03", "--today", "2027-03-01")["added"][1]["period"] == "2026"
        cwb = load_workbook(resolve("company"))  # upgrade: an old workbook gets the new sheet/column
        del cwb["Payments in"]; cwb.save(resolve("company"))
        assert "Payments in" in run("init")["upgraded"]["Company.xlsx"]
        att = ROOT / COMPANY / "Attendance"
        kwb = Workbook(); kws = kwb.active; kws.title = "Nëntor 2026"
        kws.append(["Data", "Dita", "A", "B", "TOTAL ORË"])
        for day in range(1, 31):
            kws.append([f"{day:02d}.11.2026", None, 0, 0, f"=SUM(C{day + 1}:D{day + 1})"])
        kwb.save(att / "Kohe_Shenues_2026.xlsx")
        run("add", "site:Test Site", "Attendance", '{"Date":"2026-11-14","Worker":"Z","Hours":8}')
        global ACE_ATTENDANCE
        ACE_ATTENDANCE = Path(tmp) / "ace"; ACE_ATTENDANCE.mkdir()
        kwb.save(ACE_ATTENDANCE / "Kohe_Shenues_2026.xlsx")
        k = run("attendance-sheet", "--month", "2026-11")
        assert [f["cells_written"] for f in k["files"]] == [3, 3] and k["files"][0]["workers_not_in_sheet"] == ["z"], k
        assert load_workbook(ACE_ATTENDANCE / "Kohe_Shenues_2026.xlsx")["Nëntor 2026"]["C14"].value == 8
        assert len(list((att / "backup").glob("*.xlsx"))) == 1  # Ace's file backed up before the change
        assert [f["cells_written"] for f in run("attendance-sheet", "--month", "2026-11")["files"]] == [0, 0]
        kws2 = load_workbook(att / "Kohe_Shenues_2026.xlsx")["Nëntor 2026"]
        assert kws2["C14"].value == 8 and kws2["D14"].value == 0 and kws2["E14"].value == "=SUM(C14:D14)", kws2["C14"].value
        assert kws2["F14"].value == "Test Site"
        global INBOX
        INBOX = Path(tmp) / "inbox"; INBOX.mkdir()
        (INBOX / "a.oga").write_text("x"); (INBOX / "b.oga").write_text("y")
        f1 = run("file", str(INBOX / "a.oga"), "99 Inbox/voice/2026-11/v.oga")
        f2 = run("file", str(INBOX / "b.oga"), "99 Inbox/voice/2026-11/v.oga")
        assert f1["filed"].endswith("v.oga") and f2["filed"].endswith("v_2.oga"), (f1, f2)
        try:
            run("file", str(resolve("company")), "x.xlsx")  # not from inbox -> refused
            raise AssertionError("file outside inbox was moved")
        except SystemExit:
            pass
    print(json.dumps({"ok": True, "selftest": "passed"}))


def main(argv=None):
    p = argparse.ArgumentParser(description="Jarvis Excel tool")
    sub = p.add_subparsers(dest="cmd", required=True)
    sub.add_parser("init").set_defaults(fn=cmd_init)
    s = sub.add_parser("new-site"); s.add_argument("name"); s.set_defaults(fn=cmd_new_site)
    s = sub.add_parser("archive"); s.add_argument("name"); s.set_defaults(fn=cmd_archive)
    s = sub.add_parser("report"); s.add_argument("--month", required=True); s.add_argument("--site")
    s.set_defaults(fn=cmd_report)
    s = sub.add_parser("tax-calendar"); s.add_argument("--month", required=True); s.add_argument("--today")
    s.set_defaults(fn=cmd_tax_calendar)
    s = sub.add_parser("add"); s.add_argument("file"); s.add_argument("sheet"); s.add_argument("data"); s.set_defaults(fn=cmd_add)
    s = sub.add_parser("update"); s.add_argument("file"); s.add_argument("sheet"); s.add_argument("row", type=int)
    s.add_argument("data"); s.add_argument("--why", required=True); s.set_defaults(fn=cmd_update)
    for name, fn in (("show", cmd_show), ("sum", cmd_sum)):
        s = sub.add_parser(name); s.add_argument("file"); s.add_argument("sheet")
        if name == "sum":
            s.add_argument("column")
        s.add_argument("--where", action="append"); s.add_argument("--month")
        s.add_argument("--from", dest="since"); s.add_argument("--to", dest="until"); s.set_defaults(fn=fn)
    s = sub.add_parser("today"); s.add_argument("--date"); s.add_argument("--days", type=int, default=7)
    s.set_defaults(fn=cmd_today)
    s = sub.add_parser("attendance-sheet"); s.add_argument("--month", required=True)
    s.set_defaults(fn=cmd_attendance_sheet)
    s = sub.add_parser("file"); s.add_argument("src"); s.add_argument("dest"); s.set_defaults(fn=cmd_file)
    sub.add_parser("selftest").set_defaults(fn=cmd_selftest)
    a = p.parse_args(argv)
    a.fn(a)


if __name__ == "__main__":
    main()
